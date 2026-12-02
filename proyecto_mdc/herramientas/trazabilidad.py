#!/usr/bin/env python3
"""
trazabilidad.py · Proceso P9 (prototipo): de cada precio del Anexo 7 hacia su origen en el MdC.

Uso:
    python trazabilidad.py --mdc-dir <carpeta con los 6 MdC> --salida trazabilidad.xlsx [--mdc IND,BLQ]

Cadena (igual en los 6 MdC; verificada en la Ver2.0):
  Anexo <hoja>!H<fila> (Fee A1)                         valor pegado desde el MdC
    = MdC <hoja>!H<fila> = VLOOKUP(E, PRICING!B229:AF258, 23)   -> PRICING!X (Año 1 por unidad)
  PRICING fila resumen (229-258), clave = nombre del perfil/subservicio (col B):
    F precio mensual = D (directo: SUMIF de K de las filas de detalle con D = perfil)
                     + E (distribuido: parte del servicio C en PRICING!D218:F224)
    W unidades (FTE o unidades de tarifa) = SUMIF de M del detalle
    X..AB precio por unidad año 1..5 ; AC..AF deflactores A2..A5
  PRICING detalle (128-181): A Perfil/Distribuido, B = 'LSn'!C<fila>, C servicio, D subservicio,
    G = 'LSn'!AF<fila> costo del perfil, I % del LS, J precio mensual del LS, K = J*I precio del perfil
  LSn!E<fila> = Dimensionamiento!I<fila_dim>  -> perfil de Dimensionamiento (FTE F, tipo G, salario I)

Salida: hoja 'Resumen' (una fila por línea del Anexo, con control Fee A1 = PRICING!X) y hoja
'Detalle' (una fila por perfil/línea de costo que alimenta ese precio, hasta Dimensionamiento).
"""
import argparse
import os
import re
import sys
import warnings

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter, column_index_from_string

warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from revisar_libro import buscar  # noqa: E402

BLOQUE = {'IND': ('02_Servicios', 8, 42), 'BLQ': ('03_Bloques', 8, 42), 'B12': ('04_Combinaciones', 8, 17),
          'B13': ('04_Combinaciones', 18, 48), 'B23': ('04_Combinaciones', 49, 77), 'T123': ('05_Integral', 8, 42)}


def leer_rango(wb, hoja, r0, r1, c0='A', c1='AF'):
    out = {}
    for i, fila in enumerate(wb[hoja].iter_rows(min_row=r0, max_row=r1, min_col=column_index_from_string(c0),
                                                 max_col=column_index_from_string(c1), values_only=True), r0):
        for j, v in enumerate(fila, column_index_from_string(c0)):
            if v is not None:
                out[f'{get_column_letter(j)}{i}'] = getattr(v, 'text', v)
    return out


def trazar(cod, path):
    hoja, r0, r1 = BLOQUE[cod]
    wf = openpyxl.load_workbook(path, read_only=True)
    wv = openpyxl.load_workbook(path, read_only=True, data_only=True)
    Pf, Pv = leer_rango(wf, 'PRICING', 40, 258), leer_rango(wv, 'PRICING', 40, 258)
    Av = leer_rango(wv, hoja, r0, r1, 'A', 'P')
    Af = leer_rango(wf, hoja, 8, 80, 'H', 'H')
    Dv = leer_rango(wv, 'Dimensionamiento', 3, 79, 'A', 'I')
    ls_map = {}  # (LSn, fila) -> fila de Dimensionamiento
    for n in range(1, 11):
        s = f'LS{n}'
        if s not in wf.sheetnames:
            continue
        for k, v in leer_rango(wf, s, 240, 275, 'E', 'E').items():
            m = re.search(r'Dimensionamiento!\$?I\$?(\d+)', str(v))
            if m:
                ls_map[(s, int(k[1:]))] = int(m.group(1))
    wf.close(); wv.close()

    resumen = {Pv.get(f'B{r}'): r for r in range(230, 259) if Pv.get(f'B{r}')}
    res, det = [], []
    for r in range(r0, r1 + 1):
        perfil, rid = Av.get(f'E{r}'), Av.get(f'D{r}')
        if not perfil:
            continue
        fh = str(Af.get(f'H{r}', ''))
        for _ in range(3):  # sigue referencias internas (p. ej. B13!H18 = H8)
            mm = re.match(r'=\s*\$?H\$?(\d+)$', fh)
            if not mm:
                break
            fh = str(Af.get(f'H{mm.group(1)}', ''))
        m1 = re.match(r'=\s*PRICING!\$?G\$?(\d+)$', fh)
        if m1 and 93 <= int(m1.group(1)) <= 98:
            # LS1 (Mesa de ayuda / Mesa móvil): bloque propio de PRICING.
            # Detalle PRICING 43-64 <-> LS1!349-370 <-> Dimensionamiento 3-24 (fila - 40)
            pr = int(m1.group(1)); fee = Av.get(f'H{r}'); x = Pv.get(f'G{pr}')
            ok = isinstance(fee, (int, float)) and isinstance(x, (int, float)) and abs(fee - x) <= 1e-9 * max(1, abs(x))
            if pr == 93:
                servicio, unidades, filas = 'Mesa de ayuda', None, [(d, 'directo (servicio completo)') for d in range(43, 65)
                                                                     if Pv.get(f'C{d}') == 'Mesa de ayuda']
                mensual = Pv.get('G83')
            else:
                nombre = Pv.get(f'F{pr}'); fila_d = pr - 20          # 94->74 ... 98->78
                servicio, unidades, mensual = 'Mesa móvil', Pv.get(f'F{fila_d}'), Pv.get(f'G{pr - 10}')
                filas = [(d, 'directo') for d in range(43, 65) if Pv.get(f'D{d}') == nombre]
                filas += [(d, 'distribuido Mesa Móvil (1/5)') for d in range(43, 65)
                          if str(Pv.get(f'D{d}', '')).startswith('Distribuido')]
            res.append([cod, hoja, r, Av.get(f'A{r}'), rid, perfil, servicio, fee, pr, unidades, None, None, mensual,
                        x, 'OK' if ok else 'REVISAR'])
            for d, aporte in filas:
                fd = d - 40
                det.append([cod, hoja, r, rid, perfil, aporte, d, 'LS1', d + 306, fd, Dv.get(f'C{fd}'), Dv.get(f'E{fd}'),
                            Dv.get(f'F{fd}'), Dv.get(f'G{fd}'), Dv.get(f'I{fd}'), Pv.get(f'E{d}'), Pv.get(f'F{d}'),
                            Pv.get(f'K{d}'), Pv.get(f'H{d}')])
            continue
        pr = resumen.get(perfil)
        fee = Av.get(f'H{r}')
        x = Pv.get(f'X{pr}') if pr else None
        ok = isinstance(fee, (int, float)) and isinstance(x, (int, float)) and abs(fee - x) <= 1e-9 * max(1, abs(x))
        servicio = Pv.get(f'C{pr}') if pr else None
        res.append([cod, hoja, r, Av.get(f'A{r}'), rid, perfil, servicio, fee, pr, Pv.get(f'W{pr}') if pr else None,
                    Pv.get(f'D{pr}') if pr else None, Pv.get(f'E{pr}') if pr else None, Pv.get(f'F{pr}') if pr else None,
                    x, 'OK' if ok else 'REVISAR'])
        for d in range(128, 182):
            tipo = Pv.get(f'A{d}')
            directo = Pv.get(f'D{d}') == perfil
            distribuido = tipo == 'Distribuido' and Pv.get(f'C{d}') == servicio
            if not (directo or distribuido):
                continue
            m = re.match(r"=\s*'?(LS\d+)'?!\$?C\$?(\d+)", str(Pf.get(f'B{d}', '')))
            ls, lsf = (m.group(1), int(m.group(2))) if m else (None, None)
            fd = ls_map.get((ls, lsf))
            det.append([cod, hoja, r, rid, perfil, 'directo' if directo else 'distribuido del servicio', d,
                        ls, lsf, fd, Dv.get(f'C{fd}') if fd else None, Dv.get(f'E{fd}') if fd else None,
                        Dv.get(f'F{fd}') if fd else None, Dv.get(f'G{fd}') if fd else None,
                        Dv.get(f'I{fd}') if fd else None, Pv.get(f'G{d}'), Pv.get(f'I{d}'), Pv.get(f'K{d}'),
                        Pv.get(f'M{d}')])
    return res, det


RESUMEN_CAB = ['MdC', 'Hoja Anexo', 'Fila', 'Alcance', 'ID', 'Perfil / concepto', 'Servicio', 'Fee A1 (Anexo/MdC)',
               'PRICING fila', 'Unidades (W)', 'Precio mensual directo (D)', 'Distribuido del servicio (E)',
               'Precio mensual total (F)', 'Año 1 por unidad (X)', 'Control H = X']
DETALLE_CAB = ['MdC', 'Hoja Anexo', 'Fila', 'ID', 'Perfil / concepto', 'Aporte', 'PRICING fila detalle', 'LS',
               'Fila LS', 'Fila Dimensionamiento', 'Servicio (Dim C)', 'Perfil (Dim E)', 'FTE (Dim F)',
               'Tipo (Dim G)', 'Salario (Dim I)', 'Costo perfil 5 años (G)', '% del LS (I)',
               'Precio mensual perfil (K)', 'FTE (M)']


def escribir_reporte(R, D, salida):
    wb = openpyxl.Workbook(); wb.remove(wb.active)

    def hoja(n, cab, filas, anchos, fmt):
        ws = wb.create_sheet(n); ws.append(cab)
        for x in filas:
            ws.append(x)
        for c in ws[1]:
            c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
            c.alignment = Alignment(wrap_text=True, vertical='center')
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = Font(name='Arial', size=9)
                if c.column_letter in fmt:
                    c.number_format = fmt[c.column_letter]
        for i, w in enumerate(anchos, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'F2'; ws.auto_filter.ref = ws.dimensions
    num = '#,##0.00'
    hoja('Resumen', RESUMEN_CAB, R, [6, 16, 5, 7, 10, 40, 18, 14, 8, 10, 14, 14, 14, 14, 9],
         {'H': num, 'J': '0.00', 'K': num, 'L': num, 'M': num, 'N': num})
    hoja('Detalle', DETALLE_CAB, D, [6, 16, 5, 10, 34, 20, 9, 6, 7, 10, 16, 36, 8, 8, 10, 14, 8, 14, 7],
         {'O': num, 'P': num, 'Q': '0.0%', 'R': num, 'M': '0.00', 'S': '0.00'})
    wb.save(salida)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--mdc-dir', required=True)
    ap.add_argument('--salida', default='trazabilidad.xlsx')
    ap.add_argument('--mdc', help='solo estos escenarios (p. ej. IND,B13)')
    a = ap.parse_args()
    files = buscar(a.mdc_dir)
    R, D = [], []
    for cod in BLOQUE:
        if a.mdc and cod not in a.mdc.split(','):
            continue
        print(f'trazando {cod}…', flush=True)
        r, d = trazar(cod, files[cod])
        R += r; D += d
    escribir_reporte(R, D, a.salida)
    malos = [x for x in R if x[-1] != 'OK']
    print(f'Líneas del Anexo trazadas: {len(R)} · filas de detalle: {len(D)} · controles a revisar: {len(malos)}')
    for x in malos[:10]:
        print('   REVISAR', x[:9])
    print(f'Salida: {a.salida}')


if __name__ == '__main__':
    main()
