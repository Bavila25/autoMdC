"""Simulador con palancas (escenario recalculado aparte) y la vista Anexo 7 como grilla (editar, deshacer, guardar).

Con libros sintéticos (sin datos del cliente). Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_escenario_y_anexo.py
"""
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app.escenario import Escenarios  # noqa: E402
from app.model import Workspace  # noqa: E402
from app.visor import Visor, confirmar_anexo  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_anexo_edicion import crear_anexo, valores  # noqa: E402


def crear_mdc(ruta):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = 'PRICING'
    for r in range(1, 50):
        p[f'B{r}'] = 1000.0 + r
    p['H16'] = '=SUM(Dimensionamiento!I3:I30)'            # «precio» de LS1 que depende de los sueldos
    p['H27'] = '=H16*2'
    d = wb.create_sheet('Dimensionamiento')
    for r in range(3, 30):
        d[f'F{r}'] = 2
        d[f'I{r}'] = 1000.0
        d[f'S{r}'] = 2
        d[f'T{r}'] = '=S{r}'.format(r=r)                  # fórmula en la curva: no se toca
    d['I4'] = '=1800-J4'                                  # sueldo con fórmula
    d['J4'] = 270
    d['I5'] = '=I3*1.1'                                   # lee otra celda de la columna I: no se envuelve
    pa = wb.create_sheet('PARAMETERS')
    for i, c in enumerate('LMNOPQ'):
        pa[f'{c}229'] = 0.02 + i / 1000
    t = wb.create_sheet('CALCULA_TASA3')
    t['AE15'] = 1800
    t['AE20'] = 1800                                      # hora escrita como valor fijo: se re-enlaza
    t['AE21'] = 1700
    wb.create_sheet('Costos Relacionados')['D2'] = 'Con IA'
    s = wb.create_sheet('02_Servicios')
    for r in range(8, 43):
        s[f'D{r}'] = f'RFP-{r:02d}'
        s[f'H{r}'] = f'=PRICING!B{r}'
    wb.save(ruta)


class EscenarioTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        root = Path(self.temp.name)
        (root / 'originales').mkdir()
        crear_mdc(root / 'originales' / 'MdC_Independiente_Mg25.xlsx')
        crear_anexo(root / 'originales' / 'Anexo_7_Plantilla_Mg25.xlsx')
        self.w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()
        self.e = Escenarios()

    def cambios(self, palancas):
        return {(c['sheet'], c['addr']): c['content'] for c in self.e.cambios(self.w, 'IND', {'palancas': palancas})}

    def test_sueldos_por_ls_y_formulas(self):
        ch = self.cambios({'sueldos': {'pct': 10, 'ls': [1]}})
        self.assertAlmostEqual(ch[('Dimensionamiento', 'I3')], 1100.0)
        self.assertEqual(ch[('Dimensionamiento', 'I4')], '=(1800-J4)*1.1')       # se envuelve
        self.assertNotIn(('Dimensionamiento', 'I5'), ch)                         # lee I3: ya sube con él
        self.assertNotIn(('Dimensionamiento', 'I25'), ch)                        # fila 25 = LS2
        self.assertEqual(self.cambios({'sueldos': {'pct': 0}}), {})

    def test_fte_ipc_horas_e_ia(self):
        ch = self.cambios({'fte': {'pct': -50}})
        self.assertEqual((ch[('Dimensionamiento', 'F3')], ch[('Dimensionamiento', 'S3')]), (1.0, 1.0))
        self.assertNotIn(('Dimensionamiento', 'T3'), ch)                         # fórmula de la curva
        ch = self.cambios({'ipc': {'valores': [0.03, None, None, None, None, 0.05]}})
        self.assertEqual(ch, {('PARAMETERS', 'L229'): 0.03, ('PARAMETERS', 'Q229'): 0.05})
        ch = self.cambios({'horas_tasa': {'valor': 1750}})
        self.assertEqual(ch[('CALCULA_TASA3', 'AE15')], 1750.0)
        self.assertEqual(ch[('CALCULA_TASA3', 'AE20')], '=$AE$15')
        self.assertNotIn(('CALCULA_TASA3', 'AE21'), ch)
        self.assertEqual(self.cambios({'ia': {'valor': 'Sin IA'}}), {('Costos Relacionados', 'D2'): 'Sin IA'})
        with self.assertRaises(ValueError):
            self.cambios({'sueldos': {'pct': 900}})

    def test_palancas_y_aplicar(self):
        pal = {p['id']: p for p in self.e.palancas(self.w)}
        self.assertEqual(pal['ipc']['valores']['IND'][0], 0.02)
        self.assertEqual(pal['ia']['opciones'], ['Con IA'])
        self.assertNotIn('tasas', pal)                                           # el MdC sintético no tiene INDRA RATES
        esc = {'codes': ['IND'], 'palancas': {'sueldos': {'pct': 10, 'ls': [1]}, 'tc': {'valor': 4.1}}}
        self.assertIn('Sueldos +10 % (LS 1)', self.e.describir(self.w, esc))
        entrada = self.e.aplicar(self.w, esc)
        self.assertEqual(len(self.w.journal), 1)
        self.assertTrue(any(c['addr'] == 'I3' for c in entrada['cells']))
        self.assertEqual(self.w.contenido_actual('IND', 'Dimensionamiento', 'I3'), 1100.0)
        with self.assertRaises(ValueError):
            self.e.simular(self.w, {'codes': ['IND'], 'palancas': {}})

    @unittest.skipUnless(Workspace.excel_disponible(), 'requiere Microsoft Excel (Windows)')
    def test_simular_con_excel_no_toca_el_proyecto(self):
        with patch.object(Workspace, 'soffice_path', return_value=None):
            self.e.simular(self.w, {'codes': ['IND'], 'palancas': {'sueldos': {'pct': 10, 'ls': [1]}}})
            t0 = time.time()
            while self.e.job['running'] and time.time() - t0 < 600:
                time.sleep(.5)
        j = self.e.estado()
        self.assertIsNone(j['error'])
        m = j['resultado']['mdcs'][0]
        self.assertEqual(m['code'], 'IND')
        # PRICING!H16 = SUM(I3:I30). LS1 (filas 3-24) +10 %: I3 y filas 6-24 → 1100; I4 = (1800-270)·1,1 = 1683;
        # I5 = I3·1,1 = 1210 (sube con I3); LS2 (filas 25-29) sigue en 1000
        self.assertAlmostEqual(m['ls'][0]['total'], 1100 + 1683 + 1210 + 19 * 1100 + 5 * 1000, places=6)
        self.assertAlmostEqual(m['precio_total'], 2 * (1100 + 1683 + 1210 + 19 * 1100 + 5 * 1000), places=6)
        self.assertEqual(self.w.journal, [])                                      # el proyecto no cambió
        self.assertFalse(os.path.exists(os.path.join(self.w.cache_dir, 'escenario')))


class AnexoGrillaTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        root = Path(self.temp.name)
        (root / 'originales').mkdir()
        crear_mdc(root / 'originales' / 'MdC_Independiente_Mg25.xlsx')
        crear_anexo(root / 'originales' / 'Anexo_7_Plantilla_Mg25.xlsx')
        self.w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()
        self.v = Visor(self.w)
        self.fid = 'mdc:Anexo_7_Plantilla_Mg25.xlsx'
        self.path = os.path.join(self.w.orig_dir, 'Anexo_7_Plantilla_Mg25.xlsx')
        self.antes = valores(self.path)

    def test_pegar_varias_deshacer_y_rehacer(self):
        r = self.v.editar(self.fid, '02_Servicios', [{'addr': 'H9', 'texto': '2.000'}, {'addr': 'E10', 'texto': 'otro'}])
        self.assertEqual(r['ediciones'], 6)                                      # H9 + J/L/N/P rehechos + E10
        self.assertEqual(set(r['previo']), {'H9', 'J9', 'L9', 'N9', 'P9', 'E10'})
        self.assertEqual(r['previo']['H9'], self.antes['H9'])
        b = {(x[0], x[1]): x for x in self.v.bloque(self.fid, '02_Servicios', 9, 9, 8, 8)}
        self.assertEqual(b[(9, 8)][3], 2000.0)
        # deshacer: vuelve todo a como estaba (sin rehacer la cadena)
        d = self.v.editar(self.fid, '02_Servicios', [{'addr': a, 'contenido': c} for a, c in r['previo'].items()], crudo=True)
        self.assertEqual(d['ediciones'], 0)
        self.assertEqual(d['previo']['H9'], 2000.0)
        self.v.editar(self.fid, '02_Servicios', [{'addr': a, 'contenido': c} for a, c in d['previo'].items()], crudo=True)
        self.assertEqual(self.v.libros()[0]['ediciones'], 6)

    def test_guardar_y_confirmar_antes_de_otra_escritura(self):
        self.v.editar(self.fid, '02_Servicios', [{'addr': 'K10', 'texto': '0,2'}])
        self.assertEqual(valores(self.path), self.antes)                         # aún no se escribe
        self.assertEqual(confirmar_anexo(self.w), 4)                             # K10 + L/N/P
        v = valores(self.path)
        self.assertEqual(v['K10'], 0.2)
        self.assertAlmostEqual(v['L10'], self.antes['J10'] * 0.8, places=9)
        man = self.v.manuales('Anexo_7_Plantilla_Mg25.xlsx')['02_Servicios']
        self.assertEqual(set(man), {'K10'})                                      # los fees rehechos no se fijan
        self.assertEqual(self.v.libros()[0]['ediciones'], 0)
        self.assertEqual(confirmar_anexo(self.w), 0)
        hist = self.w._load_json('anexo_historial.json', [])
        self.assertEqual(hist[-1]['celdas'], 4)
        self.assertTrue(os.path.exists(os.path.join(self.w.orig_dir, hist[-1]['respaldo'])))

    def test_registro_de_deshacer_separado(self):
        from app.anexo_vivo import AnexoVivo
        self.w._save_json('anexo_ediciones.json', {'abc123': {'anexo': 'x.xlsx', 'antes': {}, 'despues': {}},
                                                   'Anexo_7_Plantilla_Mg25.xlsx': {'02_Servicios': {'E9': 'z'}}})
        AnexoVivo(self.w)
        self.assertIn('abc123', self.w._load_json('anexo_deshacer.json', {}))
        self.assertEqual(list(self.w._load_json('anexo_ediciones.json', {})), ['Anexo_7_Plantilla_Mg25.xlsx'])
        self.assertEqual(self.v.libros()[0]['ediciones'], 1)


if __name__ == '__main__':
    unittest.main()
