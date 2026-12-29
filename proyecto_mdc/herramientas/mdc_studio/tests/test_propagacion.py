"""Una sola regla de propagación (herramientas/propagacion.py): identidad estructural de fila y columna, filas
ambiguas, y los dos caminos (Registro y línea base) decidiendo lo mismo. Con libros sintéticos (sin datos del cliente).
Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_propagacion.py
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

AQUI = Path(__file__).resolve()
sys.path.insert(0, str(AQUI.parents[1]))
sys.path.insert(0, str(AQUI.parents[2]))
sys.path.insert(0, str(AQUI.parent))
from app import paquete as P  # noqa: E402
from app.model import Workspace  # noqa: E402
import propagacion as PR  # noqa: E402
import propagar_cambios as PC  # noqa: E402
from test_paquete import BLQ, IND, crear_mdc  # noqa: E402


def hoja(filas):
    """{celda: contenido} a partir de {fila: {columna: contenido}}."""
    return {f'{c}{r}': v for r, cs in filas.items() for c, v in cs.items()}


def tabla(n=20, desde=1, extra=None):
    """Tabla típica: rótulo en A, encabezados en la fila 1, números en B:C y una fórmula en D."""
    f = {1: {'A': 'Perfil', 'B': 'FTE', 'C': 'Sueldo', 'D': 'Total'}}
    for r in range(desde + 1, desde + n + 1):
        f[r] = {'A': f'Perfil {r}', 'B': 2, 'C': 1000.0, 'D': f'=B{r}*C{r}'}
    for r, cs in (extra or {}).items():
        f.setdefault(r, {}).update(cs)
    return hoja(f)


def calce(o, d):
    return PR.Calce(PR.lineas(o), PR.lineas(d))


def insertar_fila(h, en):
    """Lo que hace Excel al insertar una fila: todo lo de abajo baja una fila (con sus fórmulas traducidas)."""
    from openpyxl.formula.translate import Translator
    out = {}
    for a, v in h.items():
        col = ''.join(ch for ch in a if ch.isalpha())
        r = int(a[len(col):])
        if r >= en:
            nuevo = f'{col}{r + 1}'
            out[nuevo] = Translator(v, origin=a).translate_formula(nuevo) if isinstance(v, str) and v.startswith('=') else v
        else:
            out[a] = v
    return out


class Regla(unittest.TestCase):
    def test_misma_estructura_calza(self):
        c = calce(tabla(), tabla())
        self.assertIsNone(c.motivo_celda('C10'))
        self.assertIsNone(c.motivo_celda('B21'))

    def test_valores_distintos_no_rompen_el_calce(self):
        otro = {a: (v * 3 if isinstance(v, (int, float)) else v) for a, v in tabla().items()}
        self.assertIsNone(calce(tabla(), otro).motivo_celda('C10'))

    def test_fila_insertada_en_el_destino(self):
        c = calce(tabla(), insertar_fila(tabla(), 8))
        self.assertIsNone(c.motivo_celda('C5'))                          # arriba de la inserción: la misma fila
        self.assertIn('corrida +1', c.motivo_celda('C12'))               # abajo: la fila del Indep está una más abajo

    def test_tabla_corrida_en_algunas_columnas(self):
        """Como PARAMETERS 223-227 en las combinaciones: una tabla de textos 6 filas más abajo, el resto en su lugar."""
        o = tabla(30, extra={r: {'F': f'Ítem {r}', 'G': f'Detalle {r}', 'H': f'Nota {r}', 'J': f'x{r}'} for r in (10, 11)})
        d = tabla(30, extra={r + 6: {'F': f'Ítem {r}', 'G': f'Detalle {r}', 'H': f'Nota {r}', 'J': f'x{r}'} for r in (10, 11)})
        c = calce(o, d)
        self.assertIn('corrida +6', c.motivo_celda('G10'))
        self.assertIsNone(c.motivo_celda('C20'))

    def test_bloque_de_formulas_movido_con_el_rotulo_en_su_lugar(self):
        """PARAMETERS 223 en las combinaciones: el rótulo de la columna B sigue en la fila, el bloque S:X bajó 6 filas."""
        bloque = lambda r: {c: f'={c}{r - 1}*2' for c in 'STUVWX'}
        o = tabla(40, extra={12: {'B': 'IPC', **bloque(12)}})
        d = tabla(40, extra={12: {'B': 'IPC'}, 18: bloque(18)})
        c = calce(o, d)
        self.assertIn('bloque', c.motivo_celda('U12'))                   # la celda del bloque: no se escribe
        self.assertIsNone(c.motivo_celda('B12'))                         # el rótulo sí es la misma fila

    def test_formulas_propias_con_el_rotulo_en_su_lugar(self):
        """Bloques en su Dimensionamiento: el mismo perfil (rótulo en su lugar) con fórmulas propias en los meses."""
        o = tabla(30, extra={r: {c: f'={c}{r}*1' for c in 'MNOPQ'} for r in range(2, 31)})
        d = tabla(30, extra={r: {c: (f'={c}{r - 5}*1' if r == 20 else f'={c}{r}*1') for c in 'MNOPQ'} for r in range(2, 31)})
        self.assertIsNone(calce(o, d).motivo_celda('N20'))

    def test_fila_solo_numeros_entre_filas_que_calzan(self):
        o = tabla()
        o['A10'] = None                                                  # la fila 10 queda sin rótulo ni fórmula
        o['D10'] = 5.0
        self.assertIsNone(calce(o, dict(o)).motivo_celda('C10'))

    def test_bloque_solo_numeros_es_ambiguo(self):
        o = hoja({r: {'B': 1.0, 'C': 2.0} for r in range(1, 30)})
        self.assertIn('no tiene textos ni fórmulas', calce(o, dict(o)).motivo_celda('C10'))

    def test_bloque_que_el_destino_no_tiene(self):
        """ITO Palancas 14-16 en la Ronda 3: el Indep tiene ahí un bloque (rótulo y fórmulas) y los demás, nada."""
        o = hoja({14: {'B': '=C15*2'}, 15: {'B': 'Bloque propio', 'C': 3.0}, 16: {'B': '=C15+1', 'C': 'Total'}})
        self.assertIn('en el destino está vacía', calce(o, {}).motivo_celda('C15'))

    def test_columna_corrida(self):
        o = tabla()
        d = {}
        for a, v in tabla().items():                                     # una columna nueva antes de la C
            col, r = a[0], a[1:]
            d[(chr(ord(col) + 1) if col >= 'C' else col) + r] = v.replace('C', 'D').replace('B', 'B') if isinstance(v, str) and v.startswith('=') else v
        self.assertIn('columna', calce(o, d).motivo_celda('D10'))

    def test_decidir(self):
        ig = lambda a, b: a == b
        self.assertEqual(PR.decidir([1], 2, 2, ig), PR.YA_IGUAL)
        self.assertEqual(PR.decidir([1], 2, 1, ig), PR.SE_PROPAGA)
        self.assertEqual(PR.decidir([1, 5], 2, 5, ig), PR.SE_PROPAGA)    # seguía un valor intermedio del origen
        self.assertEqual(PR.decidir([1], 2, 7, ig), PR.CONFLICTO)
        self.assertEqual(PR.decidir([1], 2, 1, ig, 'la fila está corrida +1'), PR.SIN_CALCE)


class DosCaminos(unittest.TestCase):
    """Bloques con una fila insertada en el Dimensionamiento: la fila 15 del Indep es la 16 de Bloques, y la 15 de
    Bloques tiene por casualidad el mismo valor que la 15 del Indep (con la regla de antes, se propagaba ahí)."""

    def setUp(self):
        tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        (root / 'originales').mkdir()
        crear_mdc(root / 'originales' / IND)
        crear_mdc(root / 'originales' / BLQ, '03_Bloques')
        wb = openpyxl.load_workbook(root / 'originales' / BLQ)
        wb['Dimensionamiento'].insert_rows(10)                           # sin fórmulas en la hoja: no hay que traducir
        wb.save(root / 'originales' / BLQ)
        self.w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()
        self.paths = {m['code']: m['path'] for m in self.w.mdcs}
        self.assertEqual(self.w.original_content('BLQ', 'Dimensionamiento', 'I15'), self.w.original_content('IND', 'Dimensionamiento', 'I15'))

    def test_registro(self):
        self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I5', 'content': 1100.0},
                                         {'code': 'IND', 'addr': 'I15', 'content': 1300.0}])
        pr = P.propagacion(self.w, 'IND', ['BLQ'])
        self.assertEqual([c['addr'] for c in pr['cambios']['BLQ']], ['I5'])
        self.assertEqual(pr['conteo']['BLQ']['sin_calce'], 1)
        self.assertEqual(pr['sin_calce'][0][:3], ['BLQ', 'Dimensionamiento', 'I15'])
        self.assertIn('corrida +1', pr['sin_calce'][0][3])

    def test_linea_base_decide_lo_mismo(self):
        base = PC.leer(self.paths['IND'])[0]
        dn, _dc, dv = PC.leer(self.paths['BLQ'])
        cambios = {('Dimensionamiento', 'I5'): (1000, 1100.0), ('Dimensionamiento', 'I15'): (1000, 1300.0)}
        filas, ed, _cnt = PC.clasificar_destino('BLQ', cambios, dn, dv, 'IND', None, base)
        self.assertEqual({f[2]: f[3] for f in filas}, {'I5': PR.SE_PROPAGA, 'I15': PR.SIN_CALCE})
        self.assertEqual(ed, {'Dimensionamiento': {'I5': 1100.0}})

    def test_segunda_edicion_del_mismo_valor_sigue_propagando(self):
        self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I5', 'content': 1100.0}])
        for d, ch in P.propagacion(self.w, 'IND', ['BLQ'])['cambios'].items():
            self.w.edit('Dimensionamiento', ch)
        self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I5', 'content': 1200.0}])
        pr = P.propagacion(self.w, 'IND', ['BLQ'])
        self.assertEqual([(c['addr'], c['content']) for c in pr['cambios']['BLQ']], [('I5', 1200.0)])   # antes: conflicto

    def test_ruido_de_coma_flotante_no_es_conflicto(self):
        """El Indep y Bloques con el mismo número salvo el último bit (PRICING!L203 en la Ronda 3): los dos caminos
        lo llevan; antes el Registro lo marcaba conflicto y la línea base no."""
        a = 0.1 + 0.2                                                     # 0.30000000000000004
        self.assertTrue(PR.mismo_numero(a, 0.3) and not PR.mismo_numero(1.0, 1.001))
        self.assertTrue(P._igual(a, 0.3) and PC.igual(a, 0.3))
        self.assertFalse(P._igual(0.3, '=0.3*1'))
        self.assertEqual(PR.decidir([a], 5.0, 0.3, P._igual), PR.SE_PROPAGA)

    def test_hoja_que_el_destino_no_tiene(self):
        base = PC.leer(self.paths['IND'])[0]
        dn, _dc, dv = PC.leer(self.paths['BLQ'])
        dn.pop('Dimensionamiento')
        cambios = {('Dimensionamiento', 'I5'): (1000, 1100.0)}
        filas, ed, cnt = PC.clasificar_destino('BLQ', cambios, dn, dv, 'IND', None, base)
        self.assertEqual((filas[0][3], ed), (PR.SIN_HOJA, {}))            # como el Registro (sin_hoja), no «sin calce»


if __name__ == '__main__':
    unittest.main()
