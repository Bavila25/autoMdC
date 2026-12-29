#!/usr/bin/env python3
"""
propagar_cambios.py · Paso 2 del flujo del usuario: "abro el Independiente y voy MdC x MdC
actualizándolos en base al Independiente". Si se edita un MdC, los otros se ven afectados.

Idea: se guarda una LÍNEA BASE del MdC origen (por defecto el Independiente). Cuando el origen
cambia, se compara contra su línea base y cada cambio se replica en los demás MdC SOLO en las
celdas que estaban iguales al origen antes del cambio (estaban "en sincronía"). Las celdas que
ya eran distintas (propias del escenario, p. ej. FTE de un LS fuera de alcance) no se tocan y
se informan como conflicto para revisión manual.

Uso:
  1) Fijar línea base (con los 6 MdC alineados, p. ej. al cerrar una versión):
       python propagar_cambios.py base --mdc-dir CARPETA [--origen IND]
  2) Editar el origen en Excel y guardar. Luego ver qué se propagaría (no escribe nada):
       python propagar_cambios.py revisar --mdc-dir CARPETA [--hojas "Costos Relacionados,ITO Palancas"]
  3) Aplicar en COPIAS (los originales no se tocan):
       python propagar_cambios.py aplicar --mdc-dir CARPETA --salida-dir CARPETA_NUEVA [--hojas ...]
     Abrir cada copia en Excel, dejar que recalcule y guardar (los valores en caché se regeneran
     al abrir: fullCalcOnLoad). Recién entonces correr generar_anexo7.py.
  4) Volver a fijar la línea base con los archivos ya aceptados.

Notas:
  - Edición quirúrgica del XML (xlsx_io.write_package): no se pierden gráficos, comentarios ni
    vínculos. Nunca openpyxl.save().
  - Los vínculos externos se comparan por NOMBRE de archivo (el índice [n] cambia entre libros) y
    se reescriben con el índice que corresponda en cada destino; si el destino no tiene ese
    vínculo, la celda queda como conflicto.
  - Hojas del Anexo dentro del MdC (01_..08_) y hojas de trabajo (Hoja1..3) no se propagan.
  - La regla es la de propagacion.py (la misma de «Cambios automáticos» en la app): además de estar en sincronía con
    la línea base, la fila y la columna del destino tienen que ser las mismas que en el origen (identidad estructural);
    si no, la celda queda «sin calce» para revisión manual.
  - Integración: las filas de Dimensionamiento con corrimiento conocido no se propagan nunca
    (fuera de alcance por decisión del equipo) en las columnas M en adelante, que son las corridas; se listan
    para revisión manual. Las columnas hasta L (perfil, FTE, sueldos) están alineadas y se propagan en
    ambos sentidos (hacia y desde T123).
"""
import argparse
import collections
import datetime
import glob
import os
import pickle
import re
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
from revisar_libro import MDC, buscar, vinculos, nombre_archivo  # noqa: E402
import estructura_integral as EI  # noqa: E402
import propagacion as PR  # noqa: E402

HOJAS_ANEXO = re.compile(r'^0\d_')
HOJAS_TRABAJO = {'Hoja1', 'Hoja2', 'Hoja3'}


def leer(path):
    """(normalizado, crudo): normalizado usa [archivo] en vez de [n]; crudo sirve para expandir fórmulas compartidas."""
    vmap = vinculos(path)
    wb = openpyxl.load_workbook(path, read_only=True)
    norm, crudo = {}, {}
    for ws in wb:
        if HOJAS_ANEXO.match(ws.title) or ws.title in HOJAS_TRABAJO:
            continue
        n, c = {}, {}
        for i, fila in enumerate(ws.iter_rows(values_only=True), 1):
            for j, v in enumerate(fila, 1):
                if v is None:
                    continue
                v = getattr(v, 'text', v)
                a = f'{get_column_letter(j)}{i}'
                if isinstance(v, str) and v.startswith('='):
                    c[a] = v
                    v = re.sub(r'\[(\d+)\]', lambda m: '[' + nombre_archivo(vmap.get(int(m.group(1)), '?')) + ']', v)
                if isinstance(v, (datetime.datetime, datetime.date)):
                    v = v.isoformat()
                if isinstance(v, float) and v.is_integer():
                    v = int(v)
                n[a] = v
        norm[ws.title], crudo[ws.title] = n, c
    wb.close()
    return norm, crudo, vmap


def igual(a, b):
    return PR.mismo_numero(a, b) or a == b


def a_destino(valor, vmap_dest):
    """Reemplaza [archivo] por el índice [n] del destino. None si el destino no tiene ese vínculo."""
    if not (isinstance(valor, str) and valor.startswith('=') and '[' in valor):
        return valor
    inv = {nombre_archivo(t): n for n, t in vmap_dest.items()}
    falta = []

    def rep(m):
        nom = m.group(1)
        if nom in inv:
            return f'[{inv[nom]}]'
        falta.append(nom)
        return m.group(0)
    out = re.sub(r'\[([^\]]+\.xl[^\]]*)\]', rep, valor)
    return None if falta else out


def fijar_base(src, base_pkl, log=print):
    """Guarda la línea base del origen (celdas normalizadas) en base_pkl."""
    os.makedirs(os.path.dirname(base_pkl) or '.', exist_ok=True)
    norm, _c, _v = leer(src)
    with open(base_pkl, 'wb') as fh:
        pickle.dump({'archivo': os.path.basename(src), 'fecha': datetime.datetime.now().isoformat(),
                     'celdas': norm}, fh)
    return sum(len(x) for x in norm.values())


def cargar_base(base_pkl):
    with open(base_pkl, 'rb') as fh:
        return pickle.load(fh)


def cambios_origen(base, nuevo, solo=None, excl=(), log=print):
    """{(hoja, celda): (antes, ahora)} entre la línea base y el origen actual."""
    B = base['celdas']
    cambios = {}
    for h in set(B) | set(nuevo):
        if (solo and h not in solo) or h in excl:
            continue
        if h not in B or h not in nuevo:
            log(f'  aviso: hoja "{h}" {"nueva" if h not in B else "eliminada"} en el origen; no se propaga')
            continue
        for cel in set(B[h]) | set(nuevo[h]):
            antes, ahora = B[h].get(cel), nuevo[h].get(cel)
            if not igual(antes, ahora):
                cambios[(h, cel)] = (antes, ahora)
    return cambios


FUERA_T123 = 'Integral: columna sin calce con el Indep (manual)'


def estructura(files, leidos):
    """Dimensionamiento del Integral medido contra el del Indep (estructura_integral). leidos = {código: leer(...)}
    con lo ya leído; se completa con lo que falte. None si el libro no tiene los dos."""
    if 'IND' not in files or 'T123' not in files:
        return None
    for c in ('IND', 'T123'):
        if c not in leidos:
            leidos[c] = leer(files[c])
    return EI.medir(leidos['IND'][0].get('Dimensionamiento', {}), leidos['T123'][0].get('Dimensionamiento', {}))


def corrida_t123(h, cel, est=None):
    """¿Esa celda de Dimensionamiento del Integral no calza con la misma del Indep (o no se pudo comprobar)?
    Se mide con los datos (estructura_integral); las columnas hasta L (perfil, FTE, sueldos) siempre calzan.
    Sin medición (est None) toda celda desde la M cuenta como sin calce: no se adivina."""
    if h != 'Dimensionamiento':
        return False
    fila = int(re.sub(r'\D', '', cel))
    col = EI.ncol(re.sub(r'\d', '', cel))
    if col < EI.COL_M:
        return False
    return est is None or est.k_integral(fila, col) != 0


def clasificar_destino(d, cambios, dn, dv, origen=None, est=None, base=None, lineas_base=None):
    """Para un destino ya leído (dn normalizado, dv vínculos): filas del reporte, ediciones y conteo, con la regla de
    propagacion.py. base: {hoja: {celda: contenido}} de la línea base del origen, para la identidad estructural de
    fila y columna (sin base no se mide: compatibilidad). Hacia o desde el Integral, las celdas de Dimensionamiento que
    no calzan con el Indep no se propagan (est = estructura medida, por tramos).
    lineas_base: {hoja: PR.lineas(...)} ya calculadas de la base (se comparten entre destinos)."""
    ed = collections.defaultdict(dict)
    cnt = collections.Counter()
    filas = []
    calces = {}
    lineas_base = {} if lineas_base is None else lineas_base
    for (h, cel), (antes, ahora) in sorted(cambios.items()):
        actual = dn.get(h, {}).get(cel)
        if h not in dn:
            estado = PR.SIN_HOJA                           # como el Registro: esa hoja no existe en el destino
        elif 'T123' in (origen, d) and corrida_t123(h, cel, est):
            estado = FUERA_T123
        else:
            motivo = None
            if base is not None and not ('T123' in (origen, d) and h == 'Dimensionamiento'):
                if h not in calces:
                    if h not in lineas_base:
                        lineas_base[h] = PR.lineas(base.get(h, {}))
                    calces[h] = PR.Calce(lineas_base[h], PR.lineas(dn.get(h, {})))
                motivo = calces[h].motivo_celda(cel)
            estado = PR.decidir([antes], ahora, actual, igual, motivo)
            if estado == PR.SE_PROPAGA:
                val = a_destino(ahora, dv)
                if val is None and ahora is not None:
                    estado = 'conflicto: falta vínculo en destino'
                else:
                    ed[h][cel] = val
        cnt[estado] += 1
        filas.append([d, h, cel, estado, antes, ahora, actual])
    return filas, dict(ed), cnt


def detectar(files, origen, base, solo=None, excl=(), destinos=None, log=print):
    """Compara el origen con su línea base y clasifica cada cambio en cada destino.
    Devuelve {'cambios', 'filas', 'edits_por': {d: (ediciones, fórmulas crudas)}, 'conteo': {d: Counter},
    'vmaps': {d: vínculos del destino}}."""
    log(f'Leyendo origen actual {os.path.basename(files[origen])} …')
    leidos = {origen: leer(files[origen])}
    nuevo = leidos[origen][0]
    cambios = cambios_origen(base, nuevo, solo, excl, log)
    out = {'cambios': cambios, 'filas': [], 'edits_por': {}, 'conteo': {}, 'vmaps': {}}
    if not cambios:
        return out
    lista = [d for d in MDC if d != origen and (not destinos or d in destinos)]
    est = estructura(files, leidos) if 'T123' in [origen] + lista else None
    if est is not None:
        out['estructura_t123'] = est.texto()
        log(est.texto())
    lineas_base = {}
    for d in lista:
        log(f'Leyendo {d} …')
        dn, dc, dv = leidos.pop(d, None) or leer(files[d])
        filas, ed, cnt = clasificar_destino(d, cambios, dn, dv, origen, est, base['celdas'], lineas_base)
        out['filas'] += filas
        out['edits_por'][d] = (ed, dc)
        out['conteo'][d] = cnt
        out['vmaps'][d] = dv
    return out


def escribir_reporte(filas, origen, rep):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Propagación'
    ws.append(['Destino', 'Hoja', 'Celda', 'Estado', f'{origen} antes (línea base)', f'{origen} ahora', 'Destino actual'])
    for x in filas:
        ws.append(x[:4] + [str(v)[:150] for v in x[4:7]])
    for c in ws[1]:
        c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
    for col, w in zip('ABCDEFG', [8, 24, 8, 34, 50, 50, 50]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
    wb.save(rep)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('accion', choices=['base', 'revisar', 'aplicar'])
    ap.add_argument('--mdc-dir', required=True)
    ap.add_argument('--origen', default='IND', choices=list(MDC))
    ap.add_argument('--base-dir', help='carpeta de líneas base (default: <mdc-dir>/.linea_base)')
    ap.add_argument('--base-desde', help='(solo "base") archivo a usar como línea base del origen, '
                                         'p. ej. la versión anterior del Independiente')
    ap.add_argument('--hojas', help='solo estas hojas (separadas por coma)')
    ap.add_argument('--excluir-hojas', help='hojas a no propagar (separadas por coma)')
    ap.add_argument('--destinos', help='solo estos MdC (p. ej. "BLQ,B12")')
    ap.add_argument('--salida-dir', help='(aplicar) carpeta donde escribir las copias')
    ap.add_argument('--reporte', help='xlsx con el detalle (default: propagacion_<origen>.xlsx)')
    a = ap.parse_args()

    files = buscar(a.mdc_dir)
    base_dir = a.base_dir or os.path.join(a.mdc_dir, '.linea_base')
    base_pkl = os.path.join(base_dir, f'base_{a.origen}.pkl')
    log = lambda m: print(m, flush=True)

    if a.accion == 'base':
        src = a.base_desde or files[a.origen]
        print(f'Línea base de {a.origen} desde {os.path.basename(src)} …', flush=True)
        n = fijar_base(src, base_pkl)
        print(f'Guardada: {base_pkl} ({n} celdas)')
        return

    if not os.path.exists(base_pkl):
        sys.exit(f'[ERROR] No hay línea base para {a.origen}. Corre primero: base')
    base = cargar_base(base_pkl)
    print(f'Línea base de {a.origen}: {base["archivo"]} ({base["fecha"][:16]})')
    print(f'Leyendo origen actual {os.path.basename(files[a.origen])} …', flush=True)
    leidos = {a.origen: leer(files[a.origen])}
    nuevo = leidos[a.origen][0]
    solo = set(x.strip() for x in a.hojas.split(',')) if a.hojas else None
    excl = set(x.strip() for x in a.excluir_hojas.split(',')) if a.excluir_hojas else set()
    cambios = cambios_origen(base, nuevo, solo, excl, log)
    print(f'Cambios en el origen desde la línea base: {len(cambios)} celdas')
    for h, n in collections.Counter(h for h, _ in cambios).most_common():
        print(f'   {h:28} {n}')
    if not cambios:
        return

    destinos = [d for d in MDC if d != a.origen and (not a.destinos or d in a.destinos.split(','))]
    est = estructura(files, leidos) if 'T123' in [a.origen] + destinos else None
    if est is not None:
        print(est.texto())
    filas_rep, edits_por, lineas_base = [], {}, {}
    for d in destinos:
        print(f'Leyendo {d} …', flush=True)
        dn, dc, dv = leidos.pop(d, None) or leer(files[d])
        filas, ed, cnt = clasificar_destino(d, cambios, dn, dv, a.origen, est, base['celdas'], lineas_base)
        filas_rep += filas
        edits_por[d] = (ed, dc)
        print(f'   {d}: ' + ', '.join(f'{k} {v}' for k, v in cnt.most_common()))

    rep = a.reporte or f'propagacion_{a.origen}.xlsx'
    escribir_reporte(filas_rep, a.origen, rep)
    print(f'Reporte: {rep}')

    if a.accion == 'aplicar':
        if not a.salida_dir:
            sys.exit('[ERROR] aplicar requiere --salida-dir (los originales no se modifican)')
        os.makedirs(a.salida_dir, exist_ok=True)
        if os.path.abspath(a.salida_dir) == os.path.abspath(a.mdc_dir):
            sys.exit('[ERROR] --salida-dir no puede ser la carpeta de los originales')
        for d, (ed, dc) in edits_por.items():
            if not ed:
                continue
            dst = os.path.join(a.salida_dir, os.path.basename(files[d]))
            write_package(files[d], dst, ed, {h: dc.get(h, {}) for h in ed})
            print(f'  escrito {d}: {sum(len(x) for x in ed.values())} celdas -> {dst}')
        print('Abre cada copia en Excel, deja que recalcule y guarda antes de generar el Anexo.')


if __name__ == '__main__':
    main()
