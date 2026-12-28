"""Informe de la Comparativa en Excel (resumen para compartir + tabla de checks). Recibe Rondas.informe()."""
import io

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as gl
from openpyxl.worksheet.properties import PageSetupProperties

NEG, BLANCA = Font(bold=True, size=12), Font(bold=True, color='FFFFFF')
CAB, VERDE, AMBAR = (PatternFill('solid', fgColor=c) for c in ('1F3A5F', 'DCFCE7', 'FEF3C7'))
F_OK, F_NO = Font(bold=True, color='166534', size=12), Font(bold=True, color='B45309', size=12)
LINEA = Border(bottom=Side(style='thin', color='D0D5DB'))
MONTO, VAR, FTE = '#,##0', '+0.0%;-0.0%;0.0%', '0.00'


def _hoja(wb, nombre, anchos, encabezado=None):
    h = wb.create_sheet(nombre)
    for i, w in enumerate(anchos, 1):
        h.column_dimensions[gl(i)].width = w
    h.sheet_view.showGridLines = False
    h.page_setup.orientation, h.page_setup.fitToWidth, h.page_setup.fitToHeight = 'landscape', 1, 0
    h.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    if encabezado:
        _fila(h, encabezado, cabecera=True)
        h.freeze_panes = 'A2'
        h.print_title_rows = '1:1'
    return h


def _fila(h, vals, cabecera=False, formatos=()):
    k = h.max_row + 1 if h.max_row > 1 or h['A1'].value is not None else 1
    for i, v in enumerate(vals, 1):
        c = h.cell(k, i, v)
        if isinstance(v, str) and v.startswith('='):      # texto que muestra una fórmula, no una fórmula
            c.data_type = 's'
        c.alignment = Alignment(wrap_text=True, vertical='center' if cabecera else 'top')
        c.border = LINEA
        if cabecera:
            c.font, c.fill = BLANCA, CAB
        elif i <= len(formatos) and formatos[i - 1]:
            c.number_format = formatos[i - 1]
    return k


def _marca(c, estado):
    c.value = {'ok': '✓', 'alerta': '▲'}.get(estado, '')
    c.alignment = Alignment(horizontal='center', vertical='top')
    if estado:
        c.font, c.fill = (F_OK, VERDE) if estado == 'ok' else (F_NO, AMBAR)


TIPOS = (('servicio', 'Servicios'), ('perfil', 'Perfiles'), ('item', 'Ítems de costo'))
ACCION = {'agregado': 'Agregado', 'quitado': 'Quitado', 'cambiado': 'Cambiado', 'editado': 'Editado'}


def _editado(wb, r, codes, nom, ra, rb):
    """Hoja «Qué se editó»: una fila por dato cambiado de cada servicio, perfil o ítem."""
    e = r.get('ediciones')
    if not e:
        return
    h = _hoja(wb, 'Qué se editó', [8, 14, 11, 46, 32, 7, 22, 26, 30] + [11] * len(codes) + [70, 70, 36],
              ['Estado', 'Tipo', 'Acción', 'Nombre', 'Dónde', 'Fila', 'Dato', ra, rb] + [nom[c] for c in codes] + ['Qué revisar', 'Por qué', 'Nota'])
    de = lambda xs: '\n'.join(f'• {", ".join(nom.get(m, m) for m in x["mdc"])}: {x["texto"]}' for x in xs)      # noqa: E731
    for t, tit in TIPOS:
        for d in e[t]:
            n = d.get('nota')
            for i, c in enumerate(d['cambios']):
                k = _fila(h, ['', tit, ACCION[d['accion']], d['nombre'], d['donde'], d['fila'], c['campo'], c['a'], c['b']] + [''] * len(codes)
                          + ([de(d['alertas']), de(d['razones']), (('Aclarado: ' if d.get('aclarado') else '') + n['texto']) if n else ''] if i == 0 else []))
                _marca(h.cell(k, 1), d['estado'])
                for j, m in enumerate(codes):
                    if m in c['mdc'] or (i == 0 and d['por_mdc'].get(m) == 'alerta'):
                        _marca(h.cell(k, 10 + j), 'ok' if d.get('aclarado') else d['por_mdc'].get(m) or 'ok')
    h.freeze_panes = 'E2'
    h.auto_filter.ref = h.dimensions


def _parrafo(h, k, estado, t):
    h.merge_cells(start_row=k, start_column=2, end_row=k, end_column=9)
    _marca(h.cell(k, 1), estado)
    h.cell(k, 2, t).alignment = Alignment(wrap_text=True, vertical='top')
    h.row_dimensions[k].height = 15 * (1 + len(t) // 125)


def _resumen_ediciones(h, e, nom, codes):
    h.cell(4, 1, 'Qué se editó').font = NEG
    k = 4
    for t, tit in TIPOS:
        k += 1
        h.cell(k, 1, tit).font = Font(bold=True)
        h.merge_cells(start_row=k, start_column=2, end_row=k, end_column=9)
        h.cell(k, 2, e['frases'][t] + '.').alignment = Alignment(wrap_text=True, vertical='top')
        for g in e['grupos'][t]:
            k += 1
            de = '' if len(g['mdc']) == len(codes) else f' ({", ".join(nom.get(c, c) for c in g["mdc"])})'
            n = g.get('nota')
            _parrafo(h, k, g['estado'], f'{g["n"]} {tit.lower()}{de}: {g["texto"]}' + (f'. Nota: {n["texto"]}' if n else ''))
        solos = {x['texto'] for x in e['grupos'][t]}
        for d in [d for d in e[t] if d['accion'] != 'editado' or any(x['grupo'] not in solos for x in d['alertas'])][:8]:
            k += 1
            x = next((x for x in d['alertas'] if x['grupo'] not in solos), None)
            c = next((c for c in d['cambios'] if x and set(c['mdc']) & set(x['mdc'])), d['cambios'][0])
            _parrafo(h, k, d['estado'], f'{d["nombre"]} ({d["donde"]}): {c["campo"].lower()} {c["a"]} → {c["b"]}' + (
                f'. {", ".join(nom.get(m, m) for m in x["mdc"])}: {x["texto"]}' if x else ''))


def informe_xlsx(r):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ra, rb = r['rondas']
    codes = [m['code'] for m in r['mdcs']]
    nom = {m['code']: m['name'] for m in r['mdcs']}

    # ---------------------------------------------------------------- resumen
    h = _hoja(wb, 'Resumen', [24, 18, 18, 11, 11, 11, 12, 12, 50])
    h['A1'] = f'Comparativa de MdC: {ra} contra {rb}'
    h['A1'].font = Font(bold=True, size=15)
    h['A2'] = (f'{len(r["cambios"])} partes de hoja con cambios: {r["n_ok"]} con explicación (✓) y {r["n_alerta"]} por revisar (▲). '
               f'Generado el {r["fecha"][:10]}.')
    h['A3'] = ' '
    e = r.get('ediciones')
    if e:
        _resumen_ediciones(h, e, nom, codes)

    def parrafos(tit, xs, estado):
        k = h.max_row + 2
        h.cell(k, 1, tit).font = NEG
        for x in xs:
            k += 1
            t = f'{x["hoja"]} · {x["zona"]}' + (f' ({", ".join(nom.get(c, c) for c in x["mdc"])})' if x['mdc'] and len(x['mdc']) < len(codes) else '') + f': {x["texto"]}'
            _parrafo(h, k, estado, t)
    if r['titulares']['revisar']:
        parrafos('Lo que conviene revisar', r['titulares']['revisar'], 'alerta')
    if r['titulares']['entendido']:
        parrafos('Lo que cambió y se entiende', r['titulares']['entendido'], 'ok')
    h.cell(h.max_row + 2, 1, 'Precio y personas por MdC').font = NEG
    _fila(h, ['MdC', f'Precio 5 años\n{ra}', f'Precio 5 años\n{rb}', 'Variación', 'Margen', 'FTE año 1', 'FTE año 5',
              'Por revisar', 'Por qué se mueve'], True)
    for m in r['mdcs']:
        _fila(h, [m['name'], m['precio_a'], m['precio_b'], m['d'], m['margen_b'], m['fte_b'][0], m['fte_b'][4], m['alertas'],
                  m['porque']], formatos=[None, MONTO, MONTO, VAR, '0.0%', FTE, FTE])
    k = h.max_row + 2
    for tit, xs in ((f'Solo en {ra}', r.get('solo_a')), (f'Solo en {rb}', r.get('solo_b'))):
        if xs:
            h.cell(k, 1, tit).font = NEG
            h.cell(k, 2, ', '.join(xs))
            k += 1

    _editado(wb, r, codes, nom, ra, rb)

    # ---------------------------------------------------------------- tabla de checks
    c = _hoja(wb, 'Cambios', [8, 22, 38] + [11] * len(codes) + [38, 80, 80, 40],
              ['Estado', 'Hoja', 'Qué parte'] + [nom[x] for x in codes] + ['Qué cambió', 'Por qué (explicación)', 'Qué revisar', 'Nota'])
    for x in r['cambios']:
        n = x.get('nota')
        k = _fila(c, ['', x['hoja'], x['zona']] + [''] * len(codes) + [
            x['que'],
            '\n'.join(('• Equipo, ' if o['origen'] == 'equipo' else '• ') + o['texto'] for o in x['razones']),
            '\n'.join(f'• {", ".join(nom.get(m, m) for m in o["mdc"])}: {o["texto"]}' for o in x['alertas']),
            (('Aclarado: ' if x.get('aclarado') else '') + n['texto']) if n else ''])
        _marca(c.cell(k, 1), x['estado'])
        for i, m in enumerate(codes):
            e = x['por_mdc'].get(m)
            _marca(c.cell(k, 4 + i), 'ok' if e and x.get('aclarado') else e)
    c.freeze_panes = 'D2'
    c.auto_filter.ref = c.dimensions

    # ---------------------------------------------------------------- precio y tarifas
    p = _hoja(wb, 'Precio por línea', [24, 46, 16, 16, 11, 10, 10, 14, 14, 18, 14, 14],
              ['MdC', 'Línea de servicio', ra, rb, 'Variación', 'FTE antes', 'FTE ahora', 'Por FTE', 'Por tasas',
               'Por costos relacionados', 'Por margen', 'Otros'])
    for m in r['mdcs']:
        for f in m['lineas']:
            q = f['partes'] or {}
            _fila(p, [m['name'], f['linea'], f['a'], f['b'], f['d'], f['fte_a'], f['fte_b']]
                  + [q.get(x) for x in ('FTE', 'tasas', 'costos relacionados', 'margen', 'otros')],
                  formatos=[None, None, MONTO, MONTO, VAR, FTE, FTE] + [MONTO] * 5)
    p.auto_filter.ref = p.dimensions
    t = _hoja(wb, 'Tarifas año 1', [8, 24, 16, 52, 14, 14, 11, 16],
              ['Estado', 'MdC', 'RFP', 'Perfil o servicio', ra, rb, 'Variación', 'En los demás MdC'])
    for code, fs in r['fees'].items():
        for f in fs:
            k = _fila(t, ['', nom.get(code, code), f['rfp'], f['perfil'], f['a'], f['b'], f['d'], f.get('otros')],
                      formatos=[None, None, None, None, '#,##0.00', '#,##0.00', VAR, VAR])
            _marca(t.cell(k, 1), f['estado'])
    t.auto_filter.ref = t.dimensions
    if r['notas_equipo']:
        e = _hoja(wb, 'Notas del equipo', [24, 24, 10, 110], ['MdC', 'Hoja', 'Celda', 'Comentario nuevo en el Excel'])
        for x in r['notas_equipo']:
            _fila(e, [nom.get(x['mdc'], x['mdc']), x['hoja'], x['celda'], x['texto']])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()
