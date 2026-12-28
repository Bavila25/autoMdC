"""Estructura del Integral medida con los datos (estructura_integral.py, app/estructura.py), en vez de la lista fija
de filas «corridas» que hasta el 28-12-2026 usaban la palanca FTE, la propagación, Traer fórmulas y la revisión.

Con libros sintéticos (sin datos del cliente). Cada fila del Dimensionamiento imita la forma real: banda, tasa
(LS1!G…), transición, valor del año en las columnas verdes y la curva «= mes anterior».
Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_estructura.py
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
from openpyxl.utils import get_column_letter as gl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
import estructura_integral as EI  # noqa: E402
import propagar_cambios as PC  # noqa: E402
from app import estructura as ESTR  # noqa: E402
from app.escenario import Escenarios  # noqa: E402
from app.model import Workspace  # noqa: E402
from app.paquete import propagacion  # noqa: E402

c = EI.ncol
VERDES = {c(x) for x in ('V', 'AH', 'AT', 'BF', 'BR')}       # mes 1 de cada año: el valor del año, escrito


def fila(r, k_mv=0, k_wcc=0, rara=False):
    """Celdas de una fila del Dimensionamiento como {celda: contenido}. k_*: corrimiento de ese tramo (en el Integral,
    la celda del Indep de la columna x queda en x + k). rara: el tramo M:CC no se parece en nada al del Indep."""
    out = {f'F{r}': 2, f'H{r}': 3, f'I{r}': 1000.0}
    if rara:
        out.update({f'{gl(x)}{r}': f'nota {x}' for x in range(c('M'), c('CC') + 1)})
        return out
    for x in range(c('M'), c('CG') + 1):
        k = k_mv if x <= c('V') else k_wcc if x <= c('CC') else 0
        d = x + k
        prev = gl(d - 1)
        if x == c('M'):
            v = '3K - 4K'
        elif x == c('N'):
            v = 3500
        elif x == c('O'):
            v = f'={prev}{r}*2'
        elif x == c('P'):
            v = 1.0
        elif x == c('Q'):
            v = "='LS1'!$G$246"
        elif x == c('R'):
            v = f'={prev}{r}*$F{r}'
        elif x in (c('S'), c('T'), c('U')):
            v = 0.5                                            # transición
        elif x in VERDES:
            v = 2                                              # valor del año
        elif x <= c('CC'):
            v = f'={prev}{r}'                                  # curva: «= mes anterior»
        else:
            v = f'=SUM(V{r}:AG{r})/12'                         # promedios por año (CD:CG)
        out[f'{gl(d)}{r}'] = v
    return out


def hoja(filas):
    d = {}
    for f in filas:
        d.update(f)
    return d


class Medir(unittest.TestCase):
    def setUp(self):
        self.ind = hoja(fila(r) for r in range(3, 13))

    def test_alineado(self):
        e = EI.medir(self.ind, hoja(fila(r) for r in range(3, 13)))
        self.assertTrue(e.alineada())
        self.assertEqual(e.k(5, c('Z')), 0)
        self.assertIn('alineado', e.texto())

    def test_curva_corrida_en_algunas_filas(self):
        t = hoja(fila(r, k_wcc=4 if r < 6 else 0) for r in range(3, 13))
        e = EI.medir(self.ind, t)
        self.assertEqual([e.k(r, c('Z')) for r in (3, 4, 5, 6, 12)], [4, 4, 4, 0, 0])
        self.assertEqual([e.k(r, c('S')) for r in (3, 6)], [0, 0])              # M:V sigue alineado
        self.assertEqual(e.k_integral(3, c('AD')), 4)                          # AD del Integral = Z del Indep
        self.assertIsNone(e.k_integral(3, c('W')))                             # hueco que dejó el corrimiento
        self.assertIn('W:CC corrido +4', e.texto())

    def test_tramo_m_v_corrido_a_la_izquierda(self):
        t = hoja(fila(r, k_mv=-4 if r in (7, 8) else 0) for r in range(3, 13))
        e = EI.medir(self.ind, t)
        self.assertEqual([e.k(r, c('Q')) for r in (6, 7, 8, 9)], [0, -4, -4, 0])
        self.assertEqual(e.k(7, c('Z')), 0)                                    # el otro tramo no cambia

    def test_fila_que_no_calza_queda_sin_demostrar(self):
        t = hoja(fila(r, rara=(r == 10)) for r in range(3, 13))
        e = EI.medir(self.ind, t)
        self.assertIsNone(e.k(10, c('Z')))
        self.assertIsNone(e.k_integral(10, c('Z')))
        self.assertEqual(e.k(9, c('Z')), 0)
        self.assertEqual(e.k(10, c('H')), 0)                                   # hasta la L, siempre alineado
        self.assertIn('sin correspondencia demostrada en 1 fila(s) (10)', e.texto())

    def test_formulas_distintas_en_la_misma_columna_no_rompen_el_calce(self):
        t = hoja(fila(r) for r in range(3, 13))
        for r in range(3, 13):
            t[f'Q{r}'] = f"='LS2'!$G${240 + r}"                                 # cada MdC lee su tasa
        self.assertTrue(EI.medir(self.ind, t).alineada())

    def test_propagar_cambios_usa_la_medicion(self):
        e = EI.medir(self.ind, hoja(fila(r, k_wcc=4 if r == 3 else 0) for r in range(3, 13)))
        self.assertFalse(PC.corrida_t123('Dimensionamiento', 'Z5', e))
        self.assertTrue(PC.corrida_t123('Dimensionamiento', 'Z3', e))
        self.assertFalse(PC.corrida_t123('Dimensionamiento', 'H3', e))
        self.assertTrue(PC.corrida_t123('Dimensionamiento', 'Z5', None))       # sin medir: no se adivina
        self.assertFalse(PC.corrida_t123('PRICING', 'Z5', None))


def crear_mdc(ruta, celdas):
    wb = openpyxl.Workbook()
    wb.active.title = 'PRICING'
    d = wb.create_sheet('Dimensionamiento')
    for a, v in celdas.items():
        d[a] = v
    wb.save(ruta)


class EnElProyecto(unittest.TestCase):
    """Palanca FTE y propagación del paquete sobre un proyecto con Indep e Integral."""

    def proyecto(self, integral):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        (root / 'originales').mkdir()
        crear_mdc(root / 'originales' / 'MdC_Independiente.xlsx', hoja(fila(r) for r in range(3, 13)))
        crear_mdc(root / 'originales' / 'MdC_Integraciom.xlsx', integral)
        w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            w._index()
        self.assertEqual(sorted(w.codes), ['IND', 'T123'])
        return w

    @staticmethod
    def fte(w, code):
        ch = Escenarios().cambios(w, code, {'palancas': {'fte': {'pct': 10}}})
        return {x['addr'] for x in ch}

    def test_integral_alineado_mueve_las_mismas_columnas_que_el_indep(self):
        w = self.proyecto(hoja(fila(r) for r in range(3, 13)))
        t, i = self.fte(w, 'T123'), self.fte(w, 'IND')
        self.assertEqual(t, i)
        self.assertIn('S3', t)                                                 # la transición también
        self.assertFalse({a for a in t if a.startswith(('CD', 'CE', 'CF', 'CG'))})

    def test_integral_corrido_sigue_su_estructura(self):
        w = self.proyecto(hoja(fila(r, k_wcc=4 if r == 3 else 0) for r in range(3, 13)))
        t = {a for a in self.fte(w, 'T123') if a[len(a.rstrip('0123456789')):] == '3'}
        self.assertEqual(t, {'F3', 'H3', 'S3', 'T3', 'U3', 'V3', 'AL3', 'AX3', 'BJ3', 'BV3'})   # verdes +4

    def test_sin_correspondencia_la_palanca_no_se_aplica(self):
        w = self.proyecto(hoja(fila(r, rara=(r == 8)) for r in range(3, 13)))
        with self.assertRaisesRegex(ValueError, r'FTE en el Integral.*\(8\)'):
            self.fte(w, 'T123')
        self.assertTrue(self.fte(w, 'IND'))                                    # al Indep no le afecta

    def test_propagacion_del_paquete(self):
        w = self.proyecto(hoja(fila(r, k_wcc=4 if r == 3 else 0) for r in range(3, 13)))
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': a, 'content': 9} for a in ('Z3', 'Z5', 'H3')])
        pr = propagacion(w, 'IND', ['T123'])
        hechos = {x['addr'] for x in pr['cambios']['T123']}
        self.assertEqual(hechos, {'Z5', 'H3'})                                 # Z3 está corrida en el Integral
        self.assertEqual(pr['conteo']['T123']['corrida'], 1)

    def test_editar_muchas_celdas_del_indep_no_cambia_la_estructura(self):
        w = self.proyecto(hoja(fila(r) for r in range(3, 13)))
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': f'{gl(x)}{r}', 'content': 7.5}
                                    for r in range(3, 13) for x in range(c('M'), c('CC') + 1)])
        self.assertTrue(ESTR.del_proyecto(w).alineada())                      # se mide sobre los archivos subidos
        pr = propagacion(w, 'IND', ['T123'])
        self.assertEqual(pr['conteo']['T123']['corrida'], 0)
        self.assertIn('alineado', ESTR.resumen(w)['texto'])


if __name__ == '__main__':
    unittest.main()
