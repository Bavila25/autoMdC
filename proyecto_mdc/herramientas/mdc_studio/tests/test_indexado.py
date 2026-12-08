"""Indexado: lectura en paralelo, caché de la comparación entre MdC y canon() rápida.

Con libros sintéticos (sin datos del cliente). Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_indexado.py
"""
import filecmp
import math
import os
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import model  # noqa: E402
from app.model import Workspace, canon  # noqa: E402


def canon_anterior(v):
    """canon() tal como estaba antes de optimizarla: la nueva debe dar exactamente lo mismo."""
    if isinstance(v, dict):
        return ('ARR', v.get('array'))
    if isinstance(v, str) and v.startswith('='):
        v2 = re.sub(r'\[\d+\]', '', v).replace("'", '')
        try:
            return float(v2[1:])
        except ValueError:
            return v2
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    return v


def crear_mdc(ruta, variante):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = 'PRICING'
    for r in range(1, 40):
        p[f'A{r}'] = f'Perfil {r}'
        p[f'B{r}'] = r * 10
        p[f'C{r}'] = f'=B{r}*1.25'
        p[f'D{r}'] = f"='Dimensionamiento'!F{r}+[1]PARAMETERS!L229"
    if variante:                                     # diferencias controladas entre «escenarios»
        p['B5'] = 999
        p['C7'] = '=B7*1.30'
        p['E3'] = 'solo en este'
    d = wb.create_sheet('Dimensionamiento')
    for r in range(1, 40):
        d[f'F{r}'] = 2 if r % 3 else 1.0
        d[f'G{r}'] = f'=SUM(F$1:F{r})'
        d[f'H{r}'] = f'=PRICING!C{r}/G{r}'
    if variante == 2:
        d['F10'] = True
        d['G12'] = '=5'
    wb.create_sheet('DASHBOARD')['C9'] = 0.25
    wb.save(ruta)


class CanonTests(unittest.TestCase):
    def test_igual_que_la_anterior(self):
        valores = [None, True, False, 0, 1, 1.0, -3, 2.5, '', 'texto', '=', '=A1', '=5', '= 5', '=-1.5', '=+2',
                   '=.5', '=1e3', '=inf', '=nan', '=NAN()', "='Hoja 1'!A1", '=[1]PARAMETERS!L229', '=[12]X!A1+[3]Y!B2',
                   "='[2]Hoja'!$A$1", '=SI(A1>0;1;2)', '=Infinity', '=1_000', '=١', '=²', {'array': '=A1:A3', 'ref': 'B1'},
                   '=[1]', "=''", '=1.0.0', '=-', '=e5', '=N', '=i']
        for v in valores:
            a, b = canon_anterior(v), canon(v)
            if isinstance(a, float) and math.isnan(a):
                self.assertTrue(isinstance(b, float) and math.isnan(b), v)
            else:
                self.assertEqual((type(a), a), (type(b), b), v)


class IndexadoTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.root = Path(cls.temp.name)
        cls.libros = cls.root / 'libros'
        cls.libros.mkdir()
        for nombre, var in (('MdC_Independiente.xlsx', 0), ('MdC_Bloques.xlsx', 1), ('MdC_Integracion.xlsx', 2)):
            crear_mdc(cls.libros / nombre, var)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def _ws(self, nombre, workers):
        carpeta = self.root / nombre
        (carpeta / 'originales').mkdir(parents=True)
        for f in self.libros.iterdir():
            (carpeta / 'originales' / f.name).write_bytes(f.read_bytes())
        w = Workspace(str(carpeta))
        with patch.dict(os.environ, {'MDC_WORKERS': str(workers)}):
            w._index()
        self.assertIsNone(w.index_job.error)
        self.assertTrue(w.ready)
        return w

    def test_paralelo_igual_que_de_a_uno(self):
        uno, par = self._ws('uno', 1), self._ws('par', 3)
        self.assertEqual(uno.codes, ['IND', 'BLQ', 'T123'])
        for k in ('meta', 'base_diff', 'matrix'):
            self.assertEqual(getattr(uno, k), getattr(par, k), k)
        self.assertEqual(list(uno.meta), list(par.meta))
        self.assertIn('B5', uno.base_diff['PRICING'])
        self.assertIn('F10', uno.base_diff['Dimensionamiento'])
        self.assertNotIn('F11', uno.base_diff['Dimensionamiento'])      # 2 en los tres
        self.assertNotIn('D8', uno.base_diff['PRICING'])                # mismo vínculo [1]
        for m in uno.mdcs:                                              # misma caché, byte a byte
            a = os.path.dirname(uno._cache_path(m['hash'], 'indice'))
            b = os.path.dirname(par._cache_path(m['hash'], 'indice'))
            fs = sorted(os.listdir(a))
            self.assertIn('dependencias.pkl', fs)                       # el grafo quedó armado
            self.assertEqual(filecmp.cmpfiles(a, b, fs, shallow=False)[1:], ([], []))
        self.assertFalse(par._grafos_armando)
        self.assertEqual(par.grafo().grafo('IND'), uno.grafo().grafo('IND'))

    def test_comparacion_se_lee_de_cache(self):
        w = self._ws('cache', 1)
        metas = [f for f in os.listdir(w.cache_dir) if f.startswith('meta_')]
        self.assertEqual(len(metas), 1)
        w2 = Workspace(w.root)
        with patch.object(Workspace, '_comparar_libros', side_effect=AssertionError('debía usar la caché')):
            w2._index()
        self.assertIsNone(w2.index_job.error)
        self.assertEqual((w2.meta, w2.base_diff, w2.matrix), (w.meta, w.base_diff, w.matrix))

    def test_cache_cambia_con_los_archivos(self):
        import time
        w = self._ws('cambia', 1)
        antes = w._meta_cache()
        self.assertGreater(w.matrix[('BLQ', 'T123')], 0)
        crear_mdc(Path(w.orig_dir) / 'MdC_Bloques.xlsx', 2)               # BLQ pasa a ser igual a T123
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            w.reload()
            time.sleep(.2)
            while w.index_job.running or w._grafos_armando:
                time.sleep(.1)
        self.assertIsNone(w.index_job.error)
        self.assertNotEqual(w._meta_cache(), antes)
        self.assertEqual([f for f in os.listdir(w.cache_dir) if f.startswith('meta_')],
                         [os.path.basename(w._meta_cache())])            # la vieja se borra
        self.assertEqual(w.matrix[('BLQ', 'T123')], 0)


class CodigosTests(unittest.TestCase):
    def test_archivos_no_reconocidos_no_repiten_codigo(self):
        with tempfile.TemporaryDirectory() as d:
            (Path(d) / 'originales').mkdir()
            for f in ('Copia1_Version_Enduser_Infra_Mg25.xlsx', 'Copia2_Version_Enduser_Infra_Mg25.xlsx',
                      'Copia3_Version_Enduser_Infra_Mg25.xlsx'):   # mismos 14 últimos caracteres
                crear_mdc(Path(d) / 'originales' / f, 0)
            w = Workspace(d)
            self.assertEqual(len(set(w.codes)), 3, w.codes)
            self.assertEqual(Workspace(d).codes, w.codes)                # estable al volver a abrir (mdcs.json)


if __name__ == '__main__':
    unittest.main()
