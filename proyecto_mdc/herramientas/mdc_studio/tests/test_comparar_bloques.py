"""Comparar dos versiones de un MdC: valores guardados y bloques de filas contiguas."""
import os
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))
from app import comparar as C  # noqa: E402


def libro(path, celdas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Costos Relacionados'
    for k, v in celdas.items():
        ws[k] = v
    wb.save(path)


class BloquesTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        base = {'B15': 'Licencias', 'B16': 'Soporte', 'B20': 'Total', 'L15': 1, 'M15': 2, 'L16': 3, 'L20': 5}
        self.a = os.path.join(self.temp.name, 'a.xlsx')
        self.b = os.path.join(self.temp.name, 'b.xlsx')
        libro(self.a, base)
        libro(self.b, {**base, 'L15': 1.1, 'M16': 4, 'L20': 6})

    def test_valores_y_bloques(self):
        r = C.comparar_mdc(self.a, self.b, log=lambda *a: None)
        self.assertEqual(r['version'], 2)
        self.assertEqual((r['n_celdas'], r['n_valor'], r['n_formula']), (3, 3, 0))
        bl = [(b['hoja'], b['rango'], b['n'], b['etiqueta']) for b in r['bloques']]
        self.assertEqual(bl, [('Costos Relacionados', 'L15:M16', 2, 'Licencias'),     # filas 15-16 juntas
                              ('Costos Relacionados', 'L20', 1, 'Total')])             # la 20 va aparte
        self.assertAlmostEqual(r['bloques'][0]['dmax'], 0.1)
        f = {x[1]: x for x in r['filas']}
        self.assertEqual(f['L15'][5:10], [1, 1.1, 0, 1, 'Licencias'])                  # valor A, B, bloque, cambia, concepto
        self.assertEqual(f['M16'][5:8], [None, 4, 0])

    def test_sin_diferencias(self):
        r = C.comparar_mdc(self.a, self.a, log=lambda *a: None)
        self.assertEqual((r['n_celdas'], r['bloques'], r['filas']), (0, [], []))


if __name__ == '__main__':
    unittest.main()
