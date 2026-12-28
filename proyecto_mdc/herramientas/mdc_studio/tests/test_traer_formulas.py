"""Traer fórmulas de otro MdC (app/traer.py) y vínculos externos (app/vinculos.py). Libros sintéticos.

Casos reales (RONDA3, 2026-12-15): Costos Relacionados F234:P234 sin el one shot; valores pegados desde Excel como
«S/ 126.841,66»; y [22], que es un archivo distinto en cada MdC (o una versión vieja, o no existe).

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_traer_formulas.py
"""
import asyncio
import os
import sys
import tempfile
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import traer as T, vinculos as V, xlsx_io  # noqa: E402
from app.model import Workspace, igual  # noqa: E402
from app.visor import Visor  # noqa: E402

IND, BLQ, INT = 'MdC_Independiente_Mg26.xlsx', 'MdC_Bloques_Mg26.xlsx', 'MdC_Integral_Mg26.xlsx'
IND_VIEJO = 'MdC_Independiente_Mg25.xlsx'
H = 'Costos Relacionados'


def crear(ruta, factor=1.0, incompleta=False, formulas=None, nombres=()):
    wb = openpyxl.Workbook()
    wb.active.title = 'DASHBOARD'
    wb.create_sheet('PRICING')['A1'] = 1
    ls = wb.create_sheet('LS1')
    for r in range(246, 256):
        ls[f'G{r}'] = r * factor
    dim = wb.create_sheet('Dimensionamiento')
    cr = wb.create_sheet(H)
    for c in 'YZ':
        for r in range(7, 13):
            cr[f'{c}{r}'] = (100.25 + r) * factor
    for r, (a, b) in {229: (7, 9), 230: (10, 12)}.items():
        cr[f'D{r}'] = 1200.6 * factor * (r - 228)
        cr[f'E{r}'] = f'=SUM(Y{a}:Y{b})+($D${r}/12)'
        cr[f'F{r}'] = f'=SUM(Z{a}:Z{b})' + ('' if incompleta and r == 230 else f'+($D${r}/12)')
    for (hoja, a), f in (formulas or {}).items():
        wb[hoja][a] = f
    for n in nombres:
        wb.defined_names[n] = openpyxl.workbook.defined_name.DefinedName(n, attr_text='DASHBOARD!$A$1')
    del dim
    wb.save(ruta)


def con_valores(ruta, valores):
    """Los valores guardados de las fórmulas (openpyxl no calcula): se escriben en el XML."""
    import re
    tmp = str(ruta) + '.tmp'
    paths = xlsx_io.sheet_xml_paths(ruta)
    with zipfile.ZipFile(ruta) as zi, zipfile.ZipFile(tmp, 'w') as zo:
        for it in zi.infolist():
            d = zi.read(it.filename)
            for h, cs in valores.items():
                if it.filename == paths[h]:
                    t = d.decode('utf-8')
                    for a, v in cs.items():
                        t, n = re.subn(rf'(<c r="{a}"[^>]*>)(<f>.*?</f>)<v\s*/>|(<c r="{a}"[^>]*>)(<f>.*?</f>)<v></v>',
                                       lambda m: f'{m.group(1) or m.group(3)}{m.group(2) or m.group(4)}<v>{v}</v>', t)
                        assert n == 1, (a, n)
                    d = t.encode('utf-8')
            zo.writestr(it, d)
    os.replace(tmp, ruta)


def vincular(ruta, vinculos, edits=None):
    """Agrega vínculos externos: [(archivo, {hoja: {celda: valor}})] quedan como los siguientes [n]."""
    base = max([0, *V.tabla(ruta)])
    plan = [{'n': base + i, 'nuevo': True, 'parte': None, 'destino': a, 'celdas': c} for i, (a, c) in enumerate(vinculos, 1)]
    tmp = str(ruta) + '.tmp'
    xlsx_io.write_package(str(ruta), tmp, edits or {}, {}, plan)
    os.replace(tmp, ruta)


class Base(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.ori = self.root / 'originales'
        self.ori.mkdir()
        self.preparar()
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.ws = Workspace(str(self.root))
            self.ws.discover()
            self.ws.start_index()
            t0 = time.time()
            while not self.ws.ready and time.time() - t0 < 60:
                time.sleep(.05)
        self.assertTrue(self.ws.ready)
        self.vis = Visor(self.ws)

    def preparar(self):
        crear(self.ori / IND)
        crear(self.ori / BLQ, 2.0, incompleta=True)

    def pedir(self, destinos=('BLQ',), hoja=H, rango='E229:F230', origen=None, **k):
        return {'origen': origen or 'mdc:' + IND, 'hoja': hoja, 'rango': rango, 'destinos': list(destinos), **k}

    def filas(self, b):
        return {x['celda']: x for x in T.previa(self.ws, self.vis, b)['destinos'][0]['filas']}

    def escrito(self, code):
        dst = str(self.root / f'salida_{code}.xlsx')
        self.ws.escribir_editado(self.ws.by_code(code), dst)
        return dst


class FormulasDelMismoLibro(Base):
    def test_completa_la_celda_que_faltaba_y_estima_con_los_datos_del_destino(self):
        p = T.previa(self.ws, self.vis, self.pedir())
        d = p['destinos'][0]
        self.assertEqual((d['cambios'], d['iguales'], d['omitidas']), (1, 3, 0))
        x = d['filas'][0]
        self.assertEqual((x['celda'], x['antes'], x['despues']), ('F230', '=SUM(Z10:Z12)', '=SUM(Z10:Z12)+($D$230/12)'))
        self.assertAlmostEqual(x['valor_despues'], 2 * (3 * 100.25 + 33) + 2 * 2 * 1200.6 / 12)

    def test_aplicar_es_una_entrada_que_se_deshace(self):
        e = T.aplicar(self.ws, self.vis, self.pedir())
        self.assertEqual([c['addr'] for c in e['cells']], ['F230'])
        self.assertIsNone(T.aplicar(self.ws, self.vis, self.pedir()))
        self.ws.revert(e['id'])
        self.assertEqual(self.ws.contenido_actual('BLQ', H, 'F230'), '=SUM(Z10:Z12)')

    def test_en_otra_celda_corre_las_referencias_relativas(self):
        x = self.filas(self.pedir(rango='E229', celda='F229'))['F229']
        self.assertEqual(x['despues'], '=SUM(Z7:Z9)+($D$229/12)')
        self.assertEqual(x['estado'], 'igual')

    def test_los_datos_fijos_no_se_traen(self):
        p = T.previa(self.ws, self.vis, self.pedir(rango='D229:F230'))
        self.assertEqual(p['constantes'], 2)

    def test_rangos_y_destinos_no_validos(self):
        for b in (self.pedir(rango='hola'), self.pedir(destinos=['IND']), self.pedir(hoja='No existe'), self.pedir(rango='A1:ZZ9999')):
            with self.assertRaises(ValueError):
                T.previa(self.ws, self.vis, b)


class IntegralCorrido(Base):
    """En el archivo del Integral la fila 25 trae M:V corrido 4 columnas a la izquierda y las demás están alineadas
    con el Indep: Traer fórmulas lo ve con los datos (estructura medida), no con una lista fija de filas."""
    def preparar(self):
        from test_estructura import fila, hoja
        dim = lambda **k: {('Dimensionamiento', a): v for a, v in hoja(fila(r, **({'k_mv': -4} if r == 25 else {}))
                                                                       if k.get('corrida') else fila(r)
                                                                       for r in range(20, 31)).items()}
        crear(self.ori / IND, formulas=dim())
        crear(self.ori / INT, 3.0, formulas=dim(corrida=True))

    def test_filas_corridas_del_integral_se_ven_en_los_datos(self):
        self.ws.edit('Dimensionamiento', [{'code': 'IND', 'addr': a, 'content': "='LS1'!G250"} for a in ('Q25', 'Q26')])
        f = self.filas(self.pedir(['T123'], 'Dimensionamiento', 'Q25:Q26'))
        self.assertEqual({a: x['estado'] for a, x in f.items()}, {'Q25': 'omitida', 'Q26': 'cambia'})
        self.assertIn('corridas', f['Q25']['notas'][0])


class Vinculos(Base):
    """El Indep y Bloques tienen el mismo libro de apoyo en distinto número; Bloques sigue al Indep; el Integral no
    tiene ningún vínculo."""
    def preparar(self):
        crear(self.ori / IND, formulas={('Dimensionamiento', f'Q{r}'): f"='LS1'!G{r + 243}" for r in range(3, 8)}, nombres=['SOLO_IND'])
        crear(self.ori / BLQ, 2.0)
        crear(self.ori / INT, 3.0)
        vincular(self.ori / IND, [('Apoyo.xlsx', {'Datos': {'A1': 5, 'A2': 7}}), ('MdC_Desarro`.xlsx', {'LS1': {'G246': 1}}), (BLQ, {'LS1': {'G246': 9}})],
                 {'DASHBOARD': {'B1': '=[1]Datos!A1*2', 'B2': '=[2]LS1!G246', 'B3': "='[3]LS1'!G246", 'B4': '=SOLO_IND+1',
                                'B5': '=SUM([1]Datos!A1:A2)', 'B6': '="[1]Datos!A1"&A9'}})
        vincular(self.ori / BLQ, [(IND_VIEJO, {'LS1': {'G246': 111}}), ('file:///C:\\Users\\x\\Downloads\\Apoyo.xlsx', {'Datos': {'A1': 5}}),
                                  (IND, {'LS1': {f'G{r}': r for r in (246, 247)}})],
                 {'Dimensionamiento': {'Q3': '=[3]LS1!G246', 'Q4': '=[3]LS1!G247', 'Q5': 12.5}, 'DASHBOARD': {'C1': '=[1]LS1!G246'}})

    def panel(self, a, code='BLQ', **k):
        return self.filas(self.pedir([code], 'DASHBOARD', a, **k))[k.get('celda', a)]

    def test_tabla_de_vinculos(self):
        self.assertEqual([x['archivo'] for x in V.tabla(str(self.ori / BLQ)).values()], [IND_VIEJO, 'Apoyo.xlsx', IND])
        self.assertEqual(V.cache(str(self.ori / IND), 1), {'Datos': {'A1': 5, 'A2': 7}})

    def test_usa_el_numero_del_destino_para_el_mismo_archivo(self):
        x = self.panel('B1')
        self.assertEqual((x['despues'], x['valor_despues']), ('=[2]Datos!A1*2', 10))

    def test_al_propio_destino_queda_sin_vinculo(self):
        self.assertEqual(self.panel('B3')['despues'], "='LS1'!G246")

    def test_lo_que_no_se_puede_se_dice_y_no_se_trae(self):
        self.assertIn('roto', self.panel('B2')['notas'][0])
        self.assertIn('SOLO_IND', self.panel('B4')['notas'][0])
        self.assertIsNone(T.aplicar(self.ws, self.vis, self.pedir(['BLQ'], 'DASHBOARD', 'B2')))

    def test_un_texto_con_corchetes_no_es_vinculo(self):
        self.assertEqual(self.panel('B6')['despues'], '="[1]Datos!A1"&A9')

    def test_version_vieja_de_un_mdc_pasa_al_archivo_actual(self):
        x = self.panel('C1', 'T123', origen='mdc:' + BLQ)
        self.assertIn(f'{IND_VIEJO} → {IND}', ' '.join(x['notas']))
        self.assertEqual((x['despues'], x['valor_despues']), ("='[1]LS1'!G246", 246))

    def test_sigue_al_indep_como_el_resto_de_la_columna(self):
        f = self.filas(self.pedir(['BLQ'], 'Dimensionamiento', 'Q3:Q5'))
        self.assertEqual([f[a]['estado'] for a in ('Q3', 'Q4', 'Q5')], ['igual', 'igual', 'cambia'])
        self.assertEqual((f['Q5']['despues'], f['Q5']['valor_despues']), ("='[3]LS1'!G248", 248))

    def test_no_corta_ni_agrega_vinculos_si_la_formula_ya_es_la_misma(self):
        self.ws.edit('Dimensionamiento', [{'code': 'BLQ', 'addr': 'Q6', 'content': "='LS1'!G249"}])      # la lee de su libro
        f = self.filas(self.pedir(['BLQ'], 'Dimensionamiento', 'Q3:Q7'))
        self.assertEqual({a: x['estado'] for a, x in f.items()}, {'Q3': 'igual', 'Q4': 'igual', 'Q5': 'cambia', 'Q6': 'igual', 'Q7': 'cambia'})
        self.assertEqual(f['Q7']['despues'], "='[3]LS1'!G250")                                            # manda la mayoría
        self.ws.edit('Dimensionamiento', [{'code': 'BLQ', 'addr': a, 'content': f"='LS1'!G{n}"} for a, n in (('Q3', 246), ('Q4', 247))])
        self.assertEqual(self.filas(self.pedir(['BLQ'], 'Dimensionamiento', 'Q7'))['Q7']['despues'], "='LS1'!G250")

    def test_completa_la_cache_del_vinculo_que_ya_existe(self):
        T.aplicar(self.ws, self.vis, self.pedir(['BLQ'], 'Dimensionamiento', 'Q5'))
        T.aplicar(self.ws, self.vis, self.pedir(['BLQ'], 'DASHBOARD', 'B5'))
        dst = self.escrito('BLQ')
        self.assertEqual(len(V.tabla(dst)), 3)
        self.assertEqual(V.cache(dst, 3), {'LS1': {'G246': 246, 'G247': 247, 'G248': 248}})
        self.assertEqual(V.cache(dst, 2), {'Datos': {'A1': 5, 'A2': 7}})

    def test_crea_el_vinculo_que_el_destino_no_tiene(self):
        b = self.pedir(['T123'], 'DASHBOARD', 'B1')
        self.assertIn('se agrega el vínculo a este MdC', self.filas(b)['B1']['notas'])
        T.aplicar(self.ws, self.vis, b)
        T.aplicar(self.ws, self.vis, self.pedir(['T123'], 'DASHBOARD', 'C1', origen='mdc:' + BLQ))
        dst = self.escrito('T123')
        self.assertEqual({n: x['archivo'] for n, x in V.tabla(dst).items()}, {1: 'Apoyo.xlsx', 2: IND})
        self.assertEqual((V.cache(dst, 1), V.cache(dst, 2)), ({'Datos': {'A1': 5}}, {'LS1': {'G246': 246}}))
        wb = openpyxl.load_workbook(dst)
        self.assertEqual((wb['DASHBOARD']['B1'].value, wb['DASHBOARD']['C1'].value), ('=[1]Datos!A1*2', "='[2]LS1'!G246"))
        self.assertEqual([x.file_link.Target for x in wb._external_links], ['Apoyo.xlsx', IND])

    def test_renumera_si_se_deshace_el_primero(self):
        e = T.aplicar(self.ws, self.vis, self.pedir(['T123'], 'DASHBOARD', 'B1'))
        T.aplicar(self.ws, self.vis, self.pedir(['T123'], 'DASHBOARD', 'C1', origen='mdc:' + BLQ))
        self.ws.revert(e['id'])
        dst = self.escrito('T123')
        self.assertEqual({n: x['archivo'] for n, x in V.tabla(dst).items()}, {1: IND})
        self.assertEqual(openpyxl.load_workbook(dst)['DASHBOARD']['C1'].value, "='[1]LS1'!G246")

    def test_cambiar_solo_el_numero_del_vinculo_si_es_un_cambio(self):
        self.assertFalse(igual('=[1]LS1!G246', '=[3]LS1!G246'))
        self.assertTrue(igual("='[3]LS1'!G246", '=[3]LS1!G246'))
        self.assertIsNotNone(self.ws.edit('DASHBOARD', [{'code': 'BLQ', 'addr': 'C1', 'content': '=[3]LS1!G246'}]))
        self.assertEqual(self.ws.ediciones('BLQ'), {'DASHBOARD': {'C1': '=[3]LS1!G246'}})
        self.assertEqual(openpyxl.load_workbook(self.escrito('BLQ'))['DASHBOARD']['C1'].value, '=[3]LS1!G246')

    def test_editar_en_varios_mdc_traduce_el_vinculo_de_cada_uno(self):
        from app import server as S

        class Pedido:
            async def json(self):
                return {'sheet': 'DASHBOARD', 'code_origen': 'IND',
                        'cambios': [{'addr': 'H1', 'texto': '=[1]Datos!A2', 'ambito': ['IND', 'BLQ', 'T123']},
                                    {'addr': 'H2', 'texto': '=[2]LS1!G246', 'ambito': ['IND', 'BLQ']}]}
        with patch.multiple(S, WS=self.ws, VIS=self.vis, need_ready=lambda: self.ws, LIB=unittest.mock.MagicMock(), AUTO=unittest.mock.MagicMock()):
            S.LIB.sincronia.return_value = []
            r = asyncio.run(S.editar(Pedido()))
        self.assertEqual([self.ws.contenido_actual(c, 'DASHBOARD', 'H1') for c in ('IND', 'BLQ', 'T123')],
                         ['=[1]Datos!A2', '=[2]Datos!A2', '=[1]Datos!A2'])
        self.assertEqual(self.ws.contenido_actual('BLQ', 'DASHBOARD', 'H2'), None)
        self.assertEqual([x[:2] for x in r['sin_adaptar']], [['BLQ', 'H2']])

    @unittest.skipUnless(Workspace.excel_disponible(), 'requiere Excel con pywin32')
    def test_excel_calcula_con_el_vinculo_nuevo(self):
        T.aplicar(self.ws, self.vis, self.pedir(['T123'], 'DASHBOARD', 'B5'))
        T.aplicar(self.ws, self.vis, self.pedir(['T123'], 'DASHBOARD', 'C1', origen='mdc:' + BLQ))
        T.aplicar(self.ws, self.vis, self.pedir(['BLQ'], 'Dimensionamiento', 'Q3:Q5'))
        libros = {c: (self.escrito(c), str(self.root / f'calc_{c}.xlsx')) for c in ('T123', 'BLQ')}
        xl = Workspace._excel_app()
        try:
            for src, out in libros.values():
                Workspace._recalc_excel(src, out, xl)
        finally:
            xl.Quit()
            del xl
        for code, h, a, v in (('T123', 'DASHBOARD', 'B5', 12), ('T123', 'DASHBOARD', 'C1', 246),
                              ('BLQ', 'Dimensionamiento', 'Q5', 248), ('BLQ', 'Dimensionamiento', 'Q3', 246)):
            wb = openpyxl.load_workbook(libros[code][1], data_only=True)
            self.assertEqual(wb[h][a].value, v, (code, h, a))
            wb.close()


class ReconocerLoPegado(Base):
    def preparar(self):
        super().preparar()
        self.val = {}
        for f, k, inc in ((IND, 1.0, False), (BLQ, 2.0, True)):
            v = {}
            for r, (a, b) in {229: (7, 9), 230: (10, 12)}.items():
                s = sum((100.25 + x) * k for x in range(a, b + 1))
                v[f'E{r}'] = s + 1200.6 * k * (r - 228) / 12
                v[f'F{r}'] = s if inc and r == 230 else v[f'E{r}']
            con_valores(self.ori / f, {H: v})
            self.val[f] = v

    @staticmethod
    def excel(x):
        return ' S/ ' + f'{x:,.2f}'.replace(',', '_').replace('.', ',').replace('_', '.') + ' '

    def pegado(self, f):
        return [[self.excel(self.val[f][f'{c}{r}']) for c in 'EF'] for r in (229, 230)]

    def test_numeros_como_los_muestra_excel(self):
        for t, v, tol in (('S/ 126.841,66', 126841.66, .005), ('(1.234)', -1234, .5), ('5%', .05, .005), ('12,50%', .125, .00005),
                          ('-S/ 3,5', -3.5, .05), ('100,00', 100, .005), ('1.340', 1340, .5)):
            x = T._texto_num(t)
            self.assertAlmostEqual(x[0], v)
            self.assertAlmostEqual(x[1], tol, delta=tol / 100)
        for t in ('Mes 1', '', None, 'VERDADERO'):
            self.assertIsNone(T._texto_num(t))

    def test_dice_de_que_mdc_y_rango_salieron(self):
        for f, code in ((IND, 'IND'), (BLQ, 'BLQ')):
            c = T.reconocer(self.ws, self.vis, self.pegado(f), H, 'E229', ['IND', 'BLQ'])
            self.assertEqual([(x['code'], x['hoja'], x['rango'], x['misma_posicion']) for x in c], [(code, H, 'E229:F230', True)])

    def test_desde_otra_hoja(self):
        self.assertEqual(T.reconocer(self.ws, self.vis, self.pegado(IND), 'DASHBOARD', 'A1', ['BLQ']), [])
        c = T.reconocer(self.ws, self.vis, self.pegado(IND), 'DASHBOARD', 'A1', ['BLQ'], todas=True)
        self.assertEqual([(x['code'], x['hoja']) for x in c], [('IND', H)])

    def test_no_molesta_si_no_esta_seguro(self):
        p = self.pegado(IND)
        otro = [list(p[0]), [p[1][0], ' S/ 1,00 ']]
        pocos = [p[0]]
        datos = [[self.excel((100.25 + r) * 1.0) for _ in 'YZ'] for r in range(7, 13)]      # Y7:Z12 son datos, no fórmulas
        for x in (otro, pocos, datos, [['1', '2'], ['3', '4']], [['a', 'b']]):
            self.assertEqual(T.reconocer(self.ws, self.vis, x, H, 'E229', ['BLQ']), [])
        self.assertEqual(T.reconocer(self.ws, self.vis, p, H, 'E229', ['IND']), [])          # son sus propias celdas


class Estimar(unittest.TestCase):
    def test_operaciones(self):
        d = {'A1': 10, 'A2': 4, 'A3': None, 'A4': 'texto', 'A5': '#REF!'}
        leer = lambda n, h, a: d.get(a)
        for f, v in (('=A1+A2*2', 18), ('=(A1-A2)/3', 2), ('=-A2^2', 16), ('=SUM(A1:A4)', 14), ('=SUM(A1,A2*2,5)-1', 22), ('=50%*A1', 5),
                     ('=MAX(A1:A2)-MIN(A1:A2)', 6), ('=A3+1', 1), ('=AVERAGE(A1:A2)', 7), ('=SUM(-A1,(A2))', -6)):
            self.assertAlmostEqual(T.estimar(f, leer), v, msg=f)
        for f in ('=A1/A3', '=A1+A4', '=SUM(A1:A5)', '=IF(A1,1,2)', '=TC_EUR_PEN*2', '=SUM(A:A)', '=A1&"x"'):
            self.assertIsNone(T.estimar(f, leer), f)


if __name__ == '__main__':
    unittest.main()
