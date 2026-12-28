"""Comparar lado a lado (app/lado.py): celdas distintas de una hoja entre un MdC del proyecto y otro libro, en vivo.
Con libros sintéticos; no toca los MdC ni los proyectos.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_lado.py
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import lado  # noqa: E402
from app.model import Workspace  # noqa: E402
from app.visor import Visor  # noqa: E402


def crear(ruta, cambios=None, sin=(), hojas=('PRICING', 'Dimensionamiento')):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = hojas[0]
    for r in range(1, 11):
        p[f'B{r}'] = 1000.0 + r
        p[f'C{r}'] = f'=B{r}*2'
    p['D1'] = "='PRICING'!B1+ 1"
    for h in hojas[1:]:
        wb.create_sheet(h)['F3'] = 2
    for a, v in (cambios or {}).items():
        p[a] = v
    for a in sin:
        p[a] = None
    wb.save(ruta)


class Lado(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        root = Path(self.temp.name)
        orig = root / 'originales'
        orig.mkdir()
        crear(orig / 'MdC_Independiente_Mg25.xlsx')
        # EU+Can: B4 otro dato, C5 otra fórmula, D1 escrita distinto (misma fórmula), B9 vacía, E2 de más
        crear(orig / 'MdC_EndUserCanales_Mg25.xlsx', {'B4': 77.0, 'C5': '=B5*3', 'D1': '=PRICING!B1+1', 'E2': 'nota'},
              sin=('B9',))
        (orig / '_comparar').mkdir()
        crear(orig / '_comparar' / 'MdC_Independiente_anterior.xlsx', {'C7': '=B7*2+1'}, hojas=('PRICING', 'Otra'))
        self.w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()
        self.assertEqual(sorted(self.w.codes), ['B12', 'IND'])
        self.v = Visor(self.w)

    def dif(self, otro, sheet='PRICING', code='IND'):
        r = lado.diferencias(self.w, self.v, code, otro, sheet)
        return dict(r['celdas']), r

    def test_dos_mdc_del_proyecto(self):
        d, r = self.dif('code:B12')
        self.assertEqual(d, {'B4': 'f', 'C5': 'f', 'B9': 'a', 'E2': 'b'})   # D1 solo está escrita distinto
        self.assertEqual(r['n'], {'f': 2, 'a': 1, 'b': 1})
        self.assertEqual([x[0] for x in r['celdas']], ['E2', 'B4', 'C5', 'B9'])   # por fila y columna
        self.assertTrue(r['hoja_en_otro'])
        self.assertEqual(self.dif('code:B12', 'Dimensionamiento')[0], {})

    def test_en_vivo_con_las_ediciones_de_la_app(self):
        self.w.edit('PRICING', [{'code': 'IND', 'sheet': 'PRICING', 'addr': 'B4', 'content': 77.0},
                                {'code': 'IND', 'sheet': 'PRICING', 'addr': 'B2', 'content': 5.0}], label='prueba')
        d, _ = self.dif('code:B12')
        self.assertNotIn('B4', d)                  # igualada en la app: deja de ser distinta
        self.assertEqual(d.get('B2'), 'f')         # editada: aparece al instante
        # el otro lado también puede ser el editado
        d2, _ = self.dif('code:IND', code='B12')
        self.assertEqual(d2.get('B2'), 'f')

    def test_contra_un_archivo_para_comparar(self):
        d, r = self.dif('cmp:MdC_Independiente_anterior.xlsx')
        self.assertEqual(d, {'C7': 'f'})
        d, r = self.dif('cmp:MdC_Independiente_anterior.xlsx', 'Dimensionamiento')
        self.assertEqual((r['celdas'], r['hoja_en_otro']), ([], False))

    def test_mdc_por_nombre_de_archivo_va_en_vivo(self):
        f = next(m['file'] for m in self.w.mdcs if m['code'] == 'B12')
        self.assertEqual(self.dif('mdc:' + f)[0], self.dif('code:B12')[0])

    def test_rechazos(self):
        with self.assertRaises(ValueError):
            lado.diferencias(self.w, self.v, 'T123', 'code:B12', 'PRICING')
        with self.assertRaises(ValueError):
            lado.diferencias(self.w, self.v, 'IND', 'code:BLQ', 'PRICING')
        with self.assertRaises(ValueError):
            lado.diferencias(self.w, self.v, 'IND', 'xyz:algo', 'PRICING')


class Normal(unittest.TestCase):
    def test_vinculos_por_destino_y_no_por_numero(self):
        a = lado.normal("='[3]LS 1'!G2+[1]X!A1", {3: 'IND', 1: 'B12'})
        b = lado.normal('=[7]LS1!G2+[2]X!A1', {7: 'IND', 2: 'B12'})
        self.assertEqual(a, b)

    def test_vinculo_al_libro_del_otro_lado_es_referencia_local(self):
        # en EU+Can, «=[n]LS1!G246» apunta al Indep: es la misma celda que «='LS1'!G246» en el Indep
        self.assertEqual(lado.normal('=[27]LS1!G246', {27: 'IND'}, 'IND'), lado.normal("='LS1'!G246", {}, 'B12'))
        self.assertNotEqual(lado.normal('=[27]LS1!G246', {27: 'IND'}), lado.normal("='LS1'!G246", {}))

    def test_numeros_y_vacios(self):
        self.assertEqual(lado.normal(5.0, {}), 5)
        self.assertIsNone(lado.normal('', {}))
        self.assertIsNone(lado.normal(None, {}))


if __name__ == '__main__':
    unittest.main()
