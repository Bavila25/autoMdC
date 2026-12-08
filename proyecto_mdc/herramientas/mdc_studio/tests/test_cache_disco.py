"""Ahorro de disco: caché comprimida (y lectura de la vieja), enlaces duros en versiones y limpieza de caché huérfana."""
import os
import pickle
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import cachepk  # noqa: E402
from app.model import Workspace, copiar_liviano  # noqa: E402


class CacheTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.dato = {f'H{r}': [f"=G{r}*(1-'02_Servicios'!I{r})", r * 1.5] for r in range(1, 3000)}   # como una hoja de MdC

    def test_guarda_comprimido_y_lee(self):
        p = os.path.join(self.temp.name, 'h000.pkl')
        cachepk.guardar(self.dato, p)
        self.assertNotEqual(open(p, 'rb').read(1), b'\x80')               # no es pickle plano
        self.assertLess(os.path.getsize(p), len(pickle.dumps(self.dato, protocol=pickle.HIGHEST_PROTOCOL)) / 2)
        self.assertEqual(cachepk.leer(p), self.dato)

    def test_lee_la_cache_vieja_sin_comprimir(self):
        p = os.path.join(self.temp.name, 'viejo.pkl')
        with open(p, 'wb') as fh:
            pickle.dump(self.dato, fh, protocol=pickle.HIGHEST_PROTOCOL)
        self.assertEqual(cachepk.leer(p), self.dato)

    def test_cache_danada_da_error_de_pickle(self):
        p = os.path.join(self.temp.name, 'roto.pkl')
        open(p, 'wb').write(b'no es nada')
        with self.assertRaises(pickle.UnpicklingError):
            cachepk.leer(p)

    def test_limpiar_cache_borra_huerfanas_y_compacta(self):
        w = Workspace(self.temp.name)
        actual, huerfana = 'a' * 32, 'b' * 32
        w.mdcs = [{'code': 'IND', 'hash': actual}]
        for h in (actual, huerfana):
            os.makedirs(os.path.join(w.cache_dir, h))
            with open(os.path.join(w.cache_dir, h, 'h000.pkl'), 'wb') as fh:
                pickle.dump(self.dato, fh, protocol=pickle.HIGHEST_PROTOCOL)
        os.makedirs(os.path.join(w.cache_dir, 'escenario'))                 # otras carpetas no se tocan
        r = w.limpiar_cache()
        self.assertEqual((r['borradas'], r['compactados']), (1, 1))
        self.assertGreater(r['bytes_liberados'], 0)
        self.assertFalse(os.path.exists(os.path.join(w.cache_dir, huerfana)))
        self.assertTrue(os.path.isdir(os.path.join(w.cache_dir, 'escenario')))
        self.assertEqual(cachepk.leer(os.path.join(w.cache_dir, actual, 'h000.pkl')), self.dato)

    def test_limpiar_cache_sin_hashes_no_borra(self):
        w = Workspace(self.temp.name)
        os.makedirs(os.path.join(w.cache_dir, 'c' * 32))
        w.mdcs = [{'code': 'IND'}]                                          # aún sin hash (indexando)
        self.assertEqual(w.limpiar_cache()['borradas'], 0)
        self.assertTrue(os.path.isdir(os.path.join(w.cache_dir, 'c' * 32)))


class EnlaceTests(unittest.TestCase):
    def test_copiar_liviano_mismo_contenido_y_reemplazo_seguro(self):
        with tempfile.TemporaryDirectory() as d:
            src, dst = os.path.join(d, 'a.xlsx'), os.path.join(d, 'b.xlsx')
            open(src, 'wb').write(b'libro v1')
            open(dst, 'wb').write(b'otro')                                  # si ya existe, se reemplaza
            copiar_liviano(src, dst)
            self.assertEqual(open(dst, 'rb').read(), b'libro v1')
            tmp = src + '.nuevo'                                            # la app reemplaza con os.replace
            open(tmp, 'wb').write(b'libro v2')
            os.replace(tmp, src)
            self.assertEqual(open(dst, 'rb').read(), b'libro v1')            # la versión guardada no cambia


class PodaTests(unittest.TestCase):
    def test_poda_solo_automaticas_viejas_y_nunca_la_vigente_ni_las_manuales(self):
        with tempfile.TemporaryDirectory() as d:
            w = Workspace(d)
            vs = []
            for i in range(9):
                vid = f'20261204_1000{i:02d}'
                vdir = os.path.join(w.out_dir, vid)
                os.makedirs(vdir)
                open(os.path.join(vdir, 'x.xlsx'), 'wb').write(b'x' * 100)
                nota = 'Antes de enviar' if i in (0, 4) else ('Recálculo para descargar' if i == 5 else 'Recálculo automático')
                vs.append({'id': vid, 'dir': vdir, 'note': nota, 'files': {}, 'entries': [],
                           'recalc': {'IND': 'r'} if i == 1 else None})   # la 1 es la última recalculada (vigente)
            w.versions = vs
            r = w.podar_versiones(maximo=3)
            quedan = [v['id'][-2:] for v in w.versions]
            # automáticas: 1,2,3,5,6,7,8 → se quedan las 3 últimas (6,7,8) + la vigente (1); manuales 0 y 4 siempre
            self.assertEqual(quedan, ['00', '01', '04', '06', '07', '08'])
            self.assertEqual(r['borradas'], 3)
            self.assertEqual(sorted(os.listdir(w.out_dir)), sorted(v['id'] for v in w.versions))
            self.assertEqual(w.podar_versiones(maximo=3)['borradas'], 0)


class PendientesTests(unittest.TestCase):
    def test_mdc_sin_ediciones_no_pide_recalculo_aunque_el_ultimo_tuviera(self):
        """Un cambio a «Todos» que luego se deshizo: los MdC que quedaron sin ediciones valen como el original."""
        with tempfile.TemporaryDirectory() as d:
            w = Workspace(d)
            orig = os.path.join(w.orig_dir, 'blq.xlsx')
            open(orig, 'wb').write(b'x')
            rec = os.path.join(w.out_dir, 'v1', 'blq.xlsx')
            os.makedirs(os.path.dirname(rec))
            open(rec, 'wb').write(b'y')
            w.mdcs = [{'code': 'IND', 'path': orig}, {'code': 'BLQ', 'path': orig}]
            w.codes = ['IND', 'BLQ']
            w.overlay = {('IND', '02_Servicios', 'H8'): (1, 'e2')}            # solo el Indep tiene una edición
            w.versions = [{'id': 'v1', 'note': 'Recálculo automático', 'entries': [],
                           'firma': {'IND': ['e1'], 'BLQ': ['e1']}, 'recalc': {'IND': rec, 'BLQ': rec}}]
            w._inertes = set()
            self.assertEqual(w.codigos_pendientes(), ['IND'])
            self.assertIsNone(w.recalc_vigente('BLQ'))                       # sus valores: los del original


class FormulasPisadasTests(unittest.TestCase):
    def test_avisa_cuando_una_formula_queda_como_valor_fijo(self):
        from app.server import _formulas_pisadas
        e = {'cells': [{'code': 'IND', 'sheet': '02_Servicios', 'addr': 'H8', 'before': '=PRICING!H27', 'after': 380000.15},
                       {'code': 'IND', 'sheet': '02_Servicios', 'addr': 'H9', 'before': 5, 'after': 6},
                       {'code': 'IND', 'sheet': '02_Servicios', 'addr': 'H10', 'before': '=A1', 'after': '=A2'}]}
        self.assertEqual(_formulas_pisadas(e), [['IND', '02_Servicios', 'H8']])
        self.assertEqual(_formulas_pisadas(None), [])


if __name__ == '__main__':
    unittest.main()
