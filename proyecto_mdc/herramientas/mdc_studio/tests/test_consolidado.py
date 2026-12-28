"""Los seis MdC en un solo libro: exportar, editar (aquí con openpyxl), traer los cambios, rechazos y edición rápida.
Con libros sintéticos; no toca los MdC ni los proyectos.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_consolidado.py
"""
import hashlib
import os
import re
import shutil
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import consolidado as C, consolidado_importar as I, server  # noqa: E402

CODES = [e[0] for e in C.ESCENARIOS]
LARGA = 'Hoja con un nombre de 31 letras'


def crear(path, i):
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = 'Costos'
    a['A1'], a['B1'], a['C1'] = 'Analista', 10 + i, '=B1*meses'
    a['D1'] = '=SUM(B1:B3)+\'Hoja "1" d\'\'uso\'!A1'
    a['E1'] = '="meses y Costos!A1: "&B1'
    a['B2'], a['B3'] = 5, 7
    a['A1'].font, a['B1'].fill = Font(bold=True), PatternFill('solid', fgColor=f'FF{i}0{i}0{i}0')
    a['B1'].number_format = '#,##0.00 "€"'
    a.column_dimensions['A'].width = 20 + i
    a.merge_cells('A5:C5')
    b = wb.create_sheet('Hoja "1" d\'uso')
    b['A1'] = '=Costos!B1'
    b['A2'] = "=AVERAGE('Costos'!B$1:B$3)"
    c = wb.create_sheet(LARGA)
    c['A1'] = i
    c.sheet_state = 'hidden'
    wb.defined_names['meses'] = DefinedName('meses', attr_text='Costos!$B$2')
    wb.defined_names['sin_uso'] = DefinedName('sin_uso', attr_text='#REF!')
    wb.save(path)


class Proyecto:
    """Lo que el consolidado usa del proyecto abierto."""

    def __init__(self, root):
        self.root, self.out_dir, self.lock = root, os.path.join(root, 'salida'), threading.RLock()
        self.codes, self.overlay, self.registro, self.nombre = list(CODES), {}, [], 'Prueba Ronda 9'
        os.makedirs(self.out_dir)
        self.libros = {}
        for i, c in enumerate(CODES):
            p = os.path.join(root, c + '.xlsx')
            crear(p, i)
            self.libros[c] = {'code': c, 'file': c + '.xlsx', 'path': p}

    def _load_json(self, n, d):
        return {'nombre': self.nombre} if n == 'proyecto.json' else d

    def by_code(self, c):
        return self.libros[c]

    def ediciones(self, c):
        out = {}
        for (k, h, a), v in self.overlay.items():
            if k == c:
                out.setdefault(h, {})[a] = v
        return out

    def recalc_vigente(self, c):
        return None

    def codigos_pendientes(self):
        return sorted({k for k, _, _ in self.overlay})

    def recalculador(self):
        return 'Excel'

    def escribir_editado(self, m, path):
        wb = openpyxl.load_workbook(m['path'])
        for h, cs in self.ediciones(m['code']).items():
            for a, v in cs.items():
                wb[h][a] = v
        wb.save(path)

    def original_content(self, c, h, a):
        return openpyxl.load_workbook(self.libros[c]['path'])[h][a].value

    def contenido_actual(self, c, h, a):
        return self.overlay[(c, h, a)] if (c, h, a) in self.overlay else self.original_content(c, h, a)

    def edit(self, hoja, celdas, label=None):
        for x in celdas:
            self.overlay[(x['code'], x['sheet'], x['addr'])] = x['content']
        self.registro.append((label, celdas))
        return {'id': 'x', 'ts': '', 'label': label, 'cells': celdas}


class Consolidado(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.w = Proyecto(os.path.join(self.tmp.name, 'p'))
        self.n = 0

    def tearDown(self):
        self.tmp.cleanup()

    def exportar(self):
        self.n += 1
        return C.exportar(self.w, os.path.join(self.w.out_dir, 'consolidados'), f'c{self.n}.xlsx')

    def editar(self, r, fn):
        p = os.path.join(self.tmp.name, 'editado.xlsx')
        wb = openpyxl.load_workbook(r['ruta'])
        fn(wb)
        wb.save(p)
        return I.previa(self.w, p, 'editado.xlsx')

    def huellas(self):
        return {c: hashlib.sha256(Path(m['path']).read_bytes()).hexdigest() for c, m in self.w.libros.items()}

    # ---- exportar
    def test_exporta_todo_sin_tocar_los_originales(self):
        antes = self.huellas()
        r = self.exportar()
        self.assertEqual(self.huellas(), antes)
        wb = openpyxl.load_workbook(r['ruta'])
        self.assertEqual(wb.sheetnames[0], C.INDICE)
        self.assertEqual(wb[C.MAPA].sheet_state, 'veryHidden')
        self.assertEqual(len(wb.sheetnames), 6 * 3 + 6 + 2)            # + una pestaña ▶ por MdC
        self.assertTrue(all(len(n) <= 31 for n in wb.sheetnames))
        for i, e in enumerate(C.ESCENARIOS):
            t = [n for n in wb.sheetnames if n.startswith(e[2] + C.SEP)]
            self.assertEqual(len(t), 3)
            s = wb[t[0]]
            self.assertEqual(s['B1'].value, 10 + i)
            self.assertIn(t[0], wb[t[1]]['A1'].value)     # la otra hoja sigue leyendo la de su propio MdC
            self.assertEqual(s['E1'].value, '="meses y Costos!A1: "&B1')
            self.assertEqual((s['A1'].font.b, s['B1'].fill.fgColor.rgb, s['B1'].number_format), (True, f'FF{i}0{i}0{i}0', '#,##0.00 "€"'))
            self.assertEqual((s.column_dimensions['A'].width, [str(m) for m in s.merged_cells.ranges]), (20 + i, ['A5:C5']))
            self.assertEqual(wb[t[2]].sheet_state, 'hidden')
        self.assertFalse(any('sin_uso' in n for n in wb.defined_names))
        self.assertTrue(any('sin_uso' in a or 'nombres definidos' in a for a in r['avisos']))

    def test_separadores_y_vistas_por_mdc(self):
        """Una pestaña ▶ por MdC antes de sus hojas y una vista personalizada por MdC (más «Todos»)."""
        r = self.exportar()
        wb = openpyxl.load_workbook(r['ruta'])
        n = wb.sheetnames
        for e in C.ESCENARIOS:
            i = n.index(C.SEPARADOR + e[2])
            self.assertTrue(n[i + 1].startswith(e[2] + C.SEP))            # sus hojas vienen a continuación
        with zipfile.ZipFile(r['ruta']) as z:
            libro = z.read('xl/workbook.xml').decode()
            vistas = re.findall(r'<customWorkbookView\s[^>]*name="([^"]*)"[^>]*guid="([^"]*)"', libro)
            self.assertEqual([v[0] for v in vistas], [C.VISTA_TODOS] + [f'{i} {e[2]}' for i, e in enumerate(C.ESCENARIOS, 1)])
            hojas = {attr_: rid for attr_, rid in re.findall(r'<sheet name="([^"]*)" sheetId="(\d+)"', libro)}
            guid = dict(vistas)

            def estado(tab, vista):
                x = z.read(f'xl/worksheets/sheet{hojas[tab]}.xml').decode()
                m = re.search(r'<customSheetView guid="' + re.escape(guid[vista]) + r'"[^>]*', x)
                self.assertIsNotNone(m, (tab, vista))
                s = re.search(r'state="(\w+)"', m.group())
                return s.group(1) if s else 'visible'
            eu, ind = 'EU+Can' + C.SEP + 'Costos', 'Indep' + C.SEP + 'Costos'
            self.assertEqual(estado(eu, '3 EU+Can'), 'visible')
            self.assertEqual(estado(ind, '3 EU+Can'), 'hidden')
            self.assertEqual(estado(ind, C.VISTA_TODOS), 'visible')
            larga = next(h for h in hojas if h.startswith('EU+Can' + C.SEP + 'Hoja con'))   # recortada a 31 letras
            self.assertEqual(estado(larga, C.VISTA_TODOS), 'hidden')          # oculta en el MdC: oculta en todas
            self.assertEqual(estado(C.SEPARADOR + 'Indep', '3 EU+Can'), 'visible')
            self.assertEqual(estado(C.INDICE, '6 Integral'), 'visible')
            self.assertEqual(estado(C.MAPA, C.VISTA_TODOS), 'veryHidden')
        p = self.editar(r, lambda wb: None)                               # las ▶ no cuentan como pestañas agregadas
        self.assertFalse(any('agregadas' in a for a in p.get('avisos', [])))

    def test_un_mdc_con_calculo_iterativo_no_impide_unir(self):
        """EU+Can con «Habilitar cálculo iterativo» (penalidades con referencia circular): el consolidado itera."""
        p = self.w.libros['B12']['path']
        wb = openpyxl.load_workbook(p)
        wb.calculation.iterate, wb.calculation.iterateCount = True, 250
        wb.save(p)
        r = self.exportar()
        with zipfile.ZipFile(r['ruta']) as z:
            calc = re.search(r'<calcPr[^>]*>', z.read('xl/workbook.xml').decode()).group()
        self.assertIn('iterate="1"', calc)
        self.assertIn('iterateCount="250"', calc)
        self.assertTrue(any('cálculo iterativo' in a for a in r['avisos']))

    def test_no_pisa_un_archivo_y_exige_los_seis(self):
        r = self.exportar()
        with self.assertRaisesRegex(ValueError, 'Ya existe'):
            C.exportar(self.w, os.path.dirname(r['ruta']), r['archivo'])
        self.w.codes.remove('B12')
        with self.assertRaisesRegex(ValueError, 'hacen falta los seis'):
            self.exportar()

    def test_cancelar_no_deja_archivos(self):
        d = os.path.join(self.w.out_dir, 'consolidados')
        with self.assertRaises(C.Cancelado):
            C.exportar(self.w, d, 'x.xlsx', None, lambda: True)
        self.assertEqual(os.listdir(d), [])

    # ---- importar
    def test_sin_cambios(self):
        r = self.exportar()
        p = I.previa(self.w, r['ruta'], r['archivo'])
        self.assertEqual((p['cambios'], p['conflictos']), ([], []))
        p = self.editar(r, lambda wb: None)
        self.assertEqual((p['cambios'], p['conflictos']), ([], []))

    def test_vuelven_solo_las_celdas_cambiadas(self):
        r, antes = self.exportar(), self.huellas()

        def fn(wb):
            wb['Indep Costos']['B1'] = 99
            wb['Bloques Costos']['B3'] = None
            wb['Integral Costos']['C1'] = "='Integral Hoja \"1\" d''uso'!A1*Integral_meses"
            wb['EU+Can Costos']['F9'] = 'nuevo'
        p = self.editar(r, fn)
        self.assertEqual(p['conflictos'], [])
        self.assertEqual({(c['code'], c['hoja'], c['addr']): c['despues'] for c in p['cambios']},
                         {('IND', 'Costos', 'B1'): 99, ('BLQ', 'Costos', 'B3'): None, ('B12', 'Costos', 'F9'): 'nuevo',
                          ('T123', 'Costos', 'C1'): "='Hoja \"1\" d''uso'!A1*meses"})
        self.assertEqual(self.w.registro, [])             # la vista previa no aplica nada
        I.aplicar(self.w, p)
        self.assertEqual(len(self.w.registro), 1)
        self.assertIn('editado.xlsx', self.w.registro[0][0])
        self.assertEqual(len(self.w.registro[0][1]), 4)
        self.assertEqual(self.huellas(), antes)

    def test_formula_que_lee_otro_mdc_es_conflicto(self):
        p = self.editar(self.exportar(), lambda wb: wb['Bloques Costos'].__setitem__('B1', "='Indep Costos'!B1"))
        self.assertEqual(p['cambios'], [])
        self.assertIn('Independiente', p['conflictos'][0]['motivo'])
        self.assertFalse(p['conflictos'][0].get('forzable'))

    def test_la_app_tambien_la_cambio(self):
        r = self.exportar()
        self.w.overlay[('IND', 'Costos', 'B1')] = 50
        p = self.editar(r, lambda wb: wb['Indep Costos'].__setitem__('B1', 60))
        c = p['conflictos'][0]
        self.assertEqual((p['cambios'], c['antes'], c['despues'], c['forzable']), ([], 50, 60, True))
        with self.assertRaisesRegex(ValueError, 'No hay cambios'):
            I.aplicar(self.w, p)
        I.aplicar(self.w, p, [c['i']])
        self.assertEqual(self.w.overlay[('IND', 'Costos', 'B1')], 60)

    def test_cambio_entre_la_vista_previa_y_aplicar(self):
        p = self.editar(self.exportar(), lambda wb: wb['Indep Costos'].__setitem__('B1', 60))
        self.w.overlay[('IND', 'Costos', 'B1')] = 50
        with self.assertRaisesRegex(ValueError, 'cambiaron en la app desde la vista previa'):
            I.aplicar(self.w, p)
        self.assertEqual(self.w.registro, [])

    def test_ediciones_de_la_app_van_en_el_libro_y_no_vuelven_como_cambio(self):
        self.w.overlay[('B13', 'Costos', 'B1')] = 77
        r = self.exportar()
        self.assertEqual(openpyxl.load_workbook(r['ruta'])['EU+Inf Costos']['B1'].value, 77)
        self.assertIn('fullCalcOnLoad', zipfile.ZipFile(r['ruta']).read('xl/workbook.xml').decode())
        self.assertEqual(I.previa(self.w, r['ruta'], '')['cambios'], [])
        p = self.editar(r, lambda wb: wb['EU+Inf Costos'].__setitem__('B1', 13))     # de vuelta al valor del original
        self.assertEqual([(c['antes'], c['despues']) for c in p['cambios']], [(77, 13)])

    def test_pestana_renombrada_y_agregada(self):
        def fn(wb):
            wb['Indep Costos']['B1'] = 1
            wb.create_sheet('Notas')
        p = self.editar(self.exportar(), fn)
        self.assertEqual(len(p['cambios']), 1)
        self.assertTrue(any('Notas' in a for a in p['avisos']))

    def test_filas_insertadas(self):
        r = self.exportar()
        p = os.path.join(self.tmp.name, 'corrido.xlsx')   # lo que hace Excel: la marca oculta baja con las filas
        with zipfile.ZipFile(r['ruta']) as a, zipfile.ZipFile(p, 'w') as z:
            for n in a.namelist():
                d = a.read(n)
                if n == 'xl/workbook.xml':
                    d = d.replace(b'$900000', b'$900001', 1)
                z.writestr(n, d)
        p = I.previa(self.w, p, '')
        self.assertEqual(p['cambios'], [])
        self.assertIn('insertaron', p['conflictos'][0]['motivo'])

    # ---- rechazos
    def rechaza(self, texto, path):
        with self.assertRaisesRegex(I.Rechazado, texto):
            I.previa(self.w, path, '')

    def test_rechaza_lo_que_no_es_un_consolidado(self):
        self.rechaza('no es un consolidado', self.w.libros['IND']['path'])
        p = os.path.join(self.tmp.name, 'f.xlsx')
        Path(p).write_bytes(b'no es un zip')
        self.rechaza('no es un libro de Excel', p)

    def test_rechaza_pestanas_que_faltan_y_mapa_tocado(self):
        r = self.exportar()
        with self.assertRaisesRegex(I.Rechazado, 'Integral Costos'):
            self.editar(r, lambda wb: wb.remove(wb['Integral Costos']))
        with self.assertRaisesRegex(I.Rechazado, 'dañada'):
            self.editar(r, lambda wb: wb[C.MAPA].__setitem__('A5', '|{}|'))

    def test_rechaza_otra_ronda_y_originales_cambiados(self):
        r = self.exportar()
        p = self.w.libros['BLQ']['path']
        shutil.copyfile(p, p + '.bak')
        crear(p, 8)
        self.rechaza('cambió el archivo original de Bloques', r['ruta'])
        shutil.copyfile(p + '.bak', p)
        self.assertEqual(I.previa(self.w, r['ruta'], '')['cambios'], [])
        otra = os.path.join(self.tmp.name, 'proyectos', 'otra')
        self.w.root = otra
        self.rechaza('es de otra ronda', r['ruta'])


class Formulas(unittest.TestCase):
    def test_ida(self):
        t = C.Traductor({'A b': 'Indep A b', 'X': 'Indep X'}, 10, 3, {'tasa': 'tasa', 'k': 'K'}, set(), 'Indep_')
        for f, g in [('X!A1+\'A b\'!$B$2', "'Indep X'!A1+'Indep A b'!$B$2"), ('[2]X!A1', "'[12]X'!A1"), ("'[1]O o'!A1", "'[11]O o'!A1"),
                     ('tasa*K$23+SUM(K:K)', 'Indep_tasa*K$23+SUM(K:K)'), ('"X!A1 tasa"&tasa', '"X!A1 tasa"&Indep_tasa'),
                     ('IF(A1=#N/A,tasa,1)', 'IF(A1=#N/A,Indep_tasa,1)')]:
            if g:
                self.assertEqual(t(f, 'X'), g)
        with self.assertRaises(C.NoSePuedeUnir):
            t('NoEsta!A1', 'X')

    def test_nombres_de_pestana(self):
        usados = set()
        n = C.nombres_pestanas([LARGA, LARGA + 'x', 'a'], 'EU+Can', usados)
        self.assertEqual(len({x.lower() for x in n.values()}), 3)
        self.assertTrue(all(len(x) <= 31 for x in n.values()))


class Escapes(unittest.TestCase):
    def test_ida_y_vuelta(self):
        for t in ('a "b" & <c>', 'uno\ndos\r\n\ttres', '&#183; tal cual', '€ ñ'):
            self.assertEqual(C.des(C.esc(t)), t)
        self.assertEqual(C.des('M01 &#183; M02 &#x20AC; &#38;amp; &#60;'), 'M01 · M02 € &amp; <')


class EdicionRapida(unittest.TestCase):
    def test_apagar_cancela_el_recalculo_programado(self):
        conf = {'auto_recalc': True}
        w = SimpleNamespace(puede_recalcular=lambda: True, _load_json=lambda n, d: conf)
        a = server.AutoRecalc()
        with patch.object(server, 'WS', w):
            a.programar(60)
            t = a.timer
            self.assertTrue(t.is_alive())
            a.detener()
            t.join(2)
            self.assertFalse(t.is_alive())
            self.assertIsNone(a.faltan())
            conf['auto_recalc'] = False
            a.programar(60)                               # en edición rápida, editar no programa nada
            self.assertIsNone(a.timer)
            a._correr(w)                                  # y uno que ya iba a salir no recalcula (no toca w.recalc_job)


if __name__ == '__main__':
    unittest.main()
