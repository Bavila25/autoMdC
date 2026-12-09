"""Pruebas de proyectos (catálogo, cambio de proyecto) y de «Crear MdC nuevo».

Adaptadas de la otra copia de MdC Studio: aquí no hay MotorVivo, Monedas ni Anexo por workspace; el cambio de
proyecto rehace Workspace, Simulador y Libro. Correr desde herramientas/mdc_studio/:
    python -m unittest tests.test_projects
"""
import glob
import json
import os
import sys
import tempfile
import time
import unittest
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app.catalogo_proyectos import CatalogoProyectos  # noqa: E402
from app import server  # noqa: E402
from app.model import Workspace  # noqa: E402
from app.proyecto import Proyecto  # noqa: E402

MDC_DIR = Path(__file__).resolve().parents[3] / 'MdC_originales'
BLQ = sorted(glob.glob(str(MDC_DIR / '*Bloques*.xlsx')))


def esperar(w, s=180):
    t = time.time()
    time.sleep(.2)                                   # que arranque el hilo de indexado
    while (w.index_job.running or (w.mdcs and not w.ready)) and time.time() - t < s:   # vacío: nunca queda «listo»
        time.sleep(.3)


class ProjectTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        (self.root / 'proyecto.json').write_text(json.dumps({'nombre': 'Proyecto original'}), encoding='utf-8')
        self.catalog = CatalogoProyectos(self.root)

    def test_legacy_workspace_and_fresh_project(self):
        self.assertEqual(self.catalog.activo(), 'principal')
        self.assertEqual(self.catalog.listar()[0]['nombre'], 'Proyecto original')
        project = self.catalog.crear('Nueva propuesta', 'Un alcance distinto')
        self.assertEqual(project['mdc'], 0)
        self.assertEqual(list((Path(project['carpeta']) / 'originales').iterdir()), [])
        self.assertEqual(self.catalog.activo(), 'principal')
        self.catalog.seleccionar(project['id'])
        reloaded = CatalogoProyectos(self.root)
        self.assertEqual(reloaded.activo(), project['id'])
        self.assertEqual(len(reloaded.listar()), 2)

    def test_invalid_and_duplicate_names(self):
        for name in ['', '   ', 'a' * 81, 'proyecto ORIGINAL']:
            with self.assertRaises(ValueError):
                self.catalog.crear(name)
        self.assertEqual(len(self.catalog.listar()), 1)

    def test_unknown_ids_do_not_escape_catalog(self):
        for pid in ['../outside', str(self.root.parent), None]:
            with self.assertRaises(ValueError):
                self.catalog.carpeta(pid)
        self.assertEqual(self.catalog.activo(), 'principal')

    def test_concurrent_duplicate_creations(self):
        def create(_):
            try:
                return self.catalog.crear('Una sola propuesta')['id']
            except ValueError:
                return None
        with ThreadPoolExecutor(max_workers=2) as pool:
            results = list(pool.map(create, range(2)))
        self.assertEqual(sum(x is not None for x in results), 1)
        self.assertEqual(len(self.catalog.listar()), 2)

    def test_switch_restores_isolated_workspace(self):
        with patch.object(server, 'CATALOGO', self.catalog), patch.object(server, 'WS', None):
            server.abrir_workspace('principal')
            esperar(server.WS, 5)
            old = server.WS
            marker = Path(old.orig_dir) / 'original.txt'
            marker.write_text('Conservar archivo', encoding='utf-8')
            journal = self.root / 'journal.json'
            journal.write_text('[]', encoding='utf-8')
            new = server.proyectos_crear({'nombre': 'Otro proyecto'})['proyecto']
            server.proyectos_abrir({'id': new['id']})
            esperar(server.WS, 5)
            self.assertEqual(Path(server.WS.root), Path(new['carpeta']))
            self.assertEqual(server.WS.journal, [])
            self.assertIs(server.SIM.ws, server.WS)
            self.assertIs(server.LIB.ws, server.WS)
            self.assertFalse((Path(new['carpeta']) / 'originales' / 'original.txt').exists())
            self.assertEqual(server.proyecto_info()['proyecto']['nombre'], 'Otro proyecto')
            server.proyectos_abrir({'id': 'principal'})
            esperar(server.WS, 5)
            self.assertEqual(Path(server.WS.root), self.root)
            self.assertEqual(marker.read_text(encoding='utf-8'), 'Conservar archivo')
            self.assertEqual(journal.read_text(encoding='utf-8'), '[]')
            with self.assertRaises(server.HTTPException):
                server.proyectos_abrir({'id': '../x'})
            self.assertEqual(self.catalog.activo(), 'principal')

    def test_busy_workspace_is_not_switched(self):
        with patch.object(server, 'CATALOGO', self.catalog), patch.object(server, 'WS', None):
            server.abrir_workspace('principal')
            esperar(server.WS, 5)
            old = server.WS
            new = self.catalog.crear('Esperar')
            old.index_job.running = True
            try:
                with self.assertRaises(ValueError):
                    server.abrir_workspace(new['id'])
                self.assertIs(server.WS, old)
                self.assertEqual(self.catalog.activo(), 'principal')
            finally:
                old.index_job.running = False


@unittest.skipUnless(BLQ, 'requiere el MdC de Bloques en proyecto_mdc/MdC_originales')
class CrearMdcTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        root = Path(cls.temp.name)
        (root / 'originales').mkdir()
        os.symlink(BLQ[0], root / 'originales' / os.path.basename(BLQ[0]))
        cls.ws = Workspace(str(root))
        cls.ws.start_index()
        esperar(cls.ws)
        cls.base = os.path.basename(BLQ[0])

    @classmethod
    def tearDownClass(cls):
        esperar(cls.ws)
        cls.temp.cleanup()

    def test_copia_y_cero(self):
        p = Proyecto(self.ws)
        info = p.info()
        self.assertEqual(info['proyecto']['mdc'], 1)
        self.assertFalse(next(r for r in info['roles'] if r['code'] == 'BLQ')['libre'])
        with self.assertRaises(ValueError):                # rol ocupado
            p.crear('Otro bloques', self.base, 'copia', 'BLQ')
        r = p.crear('Prueba copia', self.base, 'copia')
        self.assertEqual((r['code'], r['file']), ('N_PRUEBA_COPIA', 'MdC_Prueba_copia.xlsx'))
        esperar(self.ws)
        with self.assertRaises(ValueError):                # nombre repetido
            p.crear('Prueba copia', self.base, 'copia')
        r = p.crear('Mesa reducida', self.base, 'cero', '', 'escenario de prueba')
        self.assertGreater(r['celdas_en_cero'], 100)
        self.assertFalse(r['recalculado'])
        esperar(self.ws)
        codes = {m['code'] for m in self.ws.mdcs}
        self.assertTrue({'BLQ', 'N_PRUEBA_COPIA', 'N_MESA_REDUCID'} <= codes)
        dst = Path(self.ws.orig_dir) / 'MdC_Mesa_reducida.xlsx'
        charts = lambda f: sum('charts/chart' in n for n in zipfile.ZipFile(f).namelist())
        self.assertEqual(charts(dst), charts(BLQ[0]))      # se conservan los gráficos
        # FTE de Dimensionamiento en 0, fórmulas intactas
        f = self.ws.original_content('N_MESA_REDUCID', 'Dimensionamiento', 'F12')
        self.assertEqual(f, 0)
        self.assertEqual(self.ws.original_content('N_MESA_REDUCID', 'PRICING', 'H27'),
                         self.ws.original_content('BLQ', 'PRICING', 'H27'))
        fichas = {a['file']: a for a in p.info()['archivos']}
        self.assertEqual(fichas['MdC_Mesa_reducida.xlsx']['origen']['modo'], 'cero')


if __name__ == '__main__':
    unittest.main()


@unittest.skipUnless(BLQ, 'requiere el MdC de Bloques en proyecto_mdc/MdC_originales')
class ValoresVigentesTests(unittest.TestCase):
    """Un recálculo anterior no debe tapar lo que dice el archivo original (caso L7: contenido 7, se veía 360)."""

    def test_recalculo_viejo_no_tapa_el_original(self):
        import shutil
        from app import xlsx_io
        with tempfile.TemporaryDirectory() as t:
            root = Path(t)
            (root / 'originales').mkdir()
            orig = root / 'originales' / os.path.basename(BLQ[0])
            shutil.copy(BLQ[0], orig)
            os.utime(orig, (time.time() - 100, time.time() - 100))
            w = Workspace(str(root))
            w.start_index()
            esperar(w)
            code, hoja = w.mdcs[0]['code'], 'Costos Relacionados'
            antes = w.cell_detail(hoja, 'L7', code)['per'][0]
            rec = root / 'rec.xlsx'
            xlsx_io.write_package(str(orig), str(rec), {hoja: {'L7': 360}}, {})
            w.versions = [{'id': 'v', 'dir': t, 'files': {}, 'entries': [], 'firma': {}, 'recalc': {code: str(rec)}}]
            w._unified.clear()
            self.assertIsNone(w.recalc_vigente(code))            # sin ediciones: valen los valores del original
            p = w.cell_detail(hoja, 'L7', code)['per'][0]
            self.assertEqual(p['value'], antes['content'])        # constante: vale lo que dice el archivo
            os.utime(orig, None)                                   # el original cambia después (Excel, releer, subir)
            self.assertIsNone(w.recalc_vigente(code))

    def test_rehacer(self):
        with tempfile.TemporaryDirectory() as t:
            root = Path(t)
            (root / 'originales').mkdir()
            os.symlink(BLQ[0], root / 'originales' / os.path.basename(BLQ[0]))
            w = Workspace(str(root))
            w.start_index()
            esperar(w)
            code = w.mdcs[0]['code']
            e = w.edit('PRICING', [{'code': code, 'addr': 'H301', 'content': 5}])
            w.revert(e['id'])
            self.assertIsNone(w.contenido_actual(code, 'PRICING', 'H301'))
            w.rehacer(e)
            self.assertEqual(w.contenido_actual(code, 'PRICING', 'H301'), 5)
            with self.assertRaises(ValueError):                   # ya aplicada
                w.rehacer(e)
            w.revert(e['id'])
            w.edit('PRICING', [{'code': code, 'addr': 'H301', 'content': 9}])
            with self.assertRaises(ValueError):                   # la celda cambió después de deshacer
                w.rehacer(e)
