"""Trabajo pesado fuera del servidor (app/procesos.py): libros leídos en otro proceso con caché en disco, y
«Guardar versión» sin frenar a quien edita. Con libros sintéticos; no toca los MdC ni los proyectos.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_procesos.py
"""
import os
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import procesos  # noqa: E402
from app.model import Workspace  # noqa: E402


def crear(ruta, base=1000.0):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = 'PRICING'
    for r in range(1, 11):
        p[f'B{r}'] = base + r
        p[f'C{r}'] = f'=B{r}*2'
    wb.create_sheet('Dimensionamiento')['F3'] = 2     # con esta hoja se reconoce como MdC
    wb.save(ruta)


class LeerLibro(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.libro = os.path.join(self.temp.name, 'libro.xlsx')
        self.cache = os.path.join(self.temp.name, 'cache')
        crear(self.libro)

    def test_lee_en_otro_proceso_y_despues_desde_la_cache(self):
        d = procesos.leer_libro(self.libro, self.cache)
        self.assertEqual(d['PRICING']['cells']['B3'][0], 1003)
        self.assertEqual(len(os.listdir(self.cache)), 1)
        with patch.object(procesos, 'en_proceso', side_effect=AssertionError('no debía volver a leer')):
            self.assertEqual(procesos.leer_libro(self.libro, self.cache), d)

    def test_si_el_archivo_cambia_se_vuelve_a_leer(self):
        procesos.leer_libro(self.libro, self.cache)
        time.sleep(0.05)
        crear(self.libro, base=2000.0)
        os.utime(self.libro, (time.time() + 5, time.time() + 5))
        self.assertEqual(procesos.leer_libro(self.libro, self.cache)['PRICING']['cells']['B3'][0], 2003)

    def test_sin_procesos_corre_en_este_hilo(self):
        with patch.object(procesos, '_ejecutor', side_effect=OSError('sin procesos')):
            self.assertEqual(procesos.en_proceso(sum, [1, 2, 3]), 6)


class GuardarVersion(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        orig = Path(self.temp.name) / 'originales'
        orig.mkdir()
        crear(orig / 'MdC_Independiente_Mg25.xlsx')
        crear(orig / 'MdC_EndUserCanales_Mg25.xlsx', 500.0)
        self.w = Workspace(self.temp.name)
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()

    def editar(self, code, addr, v):
        self.w.edit('PRICING', [{'code': code, 'sheet': 'PRICING', 'addr': addr, 'content': v}], label='prueba')

    def test_escribe_lo_editado_en_otro_proceso(self):
        self.editar('IND', 'B2', 7.0)
        v = self.w.save_version('prueba')
        wb = openpyxl.load_workbook(v['files']['IND'])
        self.assertEqual(wb['PRICING']['B2'].value, 7)
        self.assertEqual(openpyxl.load_workbook(v['files']['B12'])['PRICING']['B2'].value, 502)
        self.assertTrue(os.path.isfile(os.path.join(v['dir'], 'registro_cambios.csv')))

    def test_editar_mientras_se_guarda_no_espera(self):
        self.editar('IND', 'B2', 7.0)
        original = Workspace.escribir_editado

        def lento(ws, *a, **k):                           # un guardado largo
            time.sleep(1.5)
            return original(ws, *a, **k)
        fin = {}
        with patch.object(Workspace, 'escribir_editado', lento):
            h = threading.Thread(target=lambda: fin.setdefault('v', self.w.save_version('lenta')))
            h.start()
            time.sleep(0.3)
            t = time.time()
            self.editar('IND', 'B4', 9.0)                  # mientras escribe
            espera = time.time() - t
            h.join()
        self.assertLess(espera, 1.0)
        v = fin['v']
        self.assertEqual(openpyxl.load_workbook(v['files']['IND'])['PRICING']['B4'].value, 1004)   # quedó para la próxima
        self.assertNotEqual(v['firma'], self.w._firma())
        v2 = self.w.save_version('siguiente')
        self.assertNotEqual(v2['id'], v['id'])
        self.assertEqual(openpyxl.load_workbook(v2['files']['IND'])['PRICING']['B4'].value, 9)


if __name__ == '__main__':
    unittest.main()
