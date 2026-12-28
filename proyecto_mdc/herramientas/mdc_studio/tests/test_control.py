"""Control de salida (app/control.py): lo que dejó la app frente a lo que ya venía en la entrada.

Con libros sintéticos (sin datos del cliente). Los valores recalculados se simulan (el recálculo real necesita Excel
o LibreOffice). Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_control.py
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import control as CTL  # noqa: E402
from app import vinculos as V  # noqa: E402
from app.model import Workspace  # noqa: E402


def crear_mdc(ruta, total_ok=True, error_previo=False):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = 'PRICING'
    for i in range(1, 11):
        p[f'H{15 + i}'] = 100.0 * i
    p['H27'] = sum(100.0 * i for i in range(1, 11)) + (0 if total_ok else 1)
    inc = wb.create_sheet('INCOMES DETAIL')
    for i in range(1, 11):
        for k in 'DEFGH':
            inc[f'{k}{12 + i}'] = 20.0 * i                   # 5 años de 20·i = 100·i
    d = wb.create_sheet('Dimensionamiento')
    for r in range(3, 8):
        d[f'F{r}'] = 2
        d[f'Q{r}'] = f'=F{r}*10'
        d[f'R{r}'] = f'=Q{r}+1'
    if error_previo:
        d['Z9'] = '#REF!'
    wb.save(ruta)


class Base(unittest.TestCase):
    IND = 'MdC_Independiente.xlsx'
    BLQ = 'MdC_Bloques.xlsx'

    def proyecto(self, antes=None, **k):
        tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        (root / 'originales').mkdir()
        crear_mdc(root / 'originales' / self.IND, **k)
        crear_mdc(root / 'originales' / self.BLQ)
        if antes:
            antes(root / 'originales')
        w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            w._index()
        self.assertEqual(sorted(w.codes), ['BLQ', 'IND'])
        return w

    @staticmethod
    def tipos(r, nivel=None):
        return sorted(x['tipo'] for x in r['items'] if nivel is None or x['nivel'] == nivel)

    @staticmethod
    def recalculado(w, valores):
        """Simula un recálculo vigente del Indep con esos valores ({hoja: {celda: valor}}, sobre los del original)."""
        def vals(code, hoja):
            if code != 'IND':
                return None, None
            base = {a: cv[1] for a, cv in (w._sheet(w.by_code(code), hoja) or {}).items()}
            base.update(valores.get(hoja, {}))
            return base, set()
        return [patch.object(w, 'recalc_vigente', lambda code, v=None: 'x' if code == 'IND' else None),
                patch.object(w, '_values_override', vals),
                patch.object(w, 'codigos_pendientes', lambda: [])]


class Control(Base):
    def test_sin_ediciones_la_salida_queda_validada(self):
        r = CTL.controlar(self.proyecto())
        self.assertEqual(r['estado'], 'validado')
        self.assertEqual(self.tipos(r), ['sin_anexo'])

    def test_formula_que_paso_a_valor_y_formula_borrada(self):
        w = self.proyecto()
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'Q3', 'content': 7}, {'code': 'IND', 'addr': 'Q4', 'content': None},
                                    {'code': 'IND', 'addr': 'F5', 'content': 3}])
        r = CTL.controlar(w)
        self.assertIn('formula_a_valor', self.tipos(r, 'advertencia'))
        self.assertIn('formula_borrada', self.tipos(r, 'advertencia'))
        x = next(x for x in r['items'] if x['tipo'] == 'formula_a_valor')
        self.assertEqual((x['mdc'], x['celdas']), ('IND', ['Dimensionamiento!Q3']))    # F5 ya era un número
        self.assertIn('sin_recalcular', self.tipos(r, 'bloqueo'))                       # editado y sin recalcular
        self.assertEqual(r['estado'], 'bloqueado')

    def test_errores_nuevos_y_los_que_ya_venian(self):
        w = self.proyecto(error_previo=True)
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'F3', 'content': 5}])
        ps = self.recalculado(w, {'Dimensionamiento': {'Q3': '#VALUE!'}})
        with ps[0], ps[1], ps[2]:
            r = CTL.controlar(w)
        e = next(x for x in r['items'] if x['tipo'] == 'errores')
        self.assertEqual((e['nivel'], e['celdas']), ('bloqueo', ['Dimensionamiento!Q3']))   # Z9 ya venía con #REF!
        self.assertIn('errores_previos', self.tipos(r, 'info'))
        self.assertNotIn('sin_recalcular', self.tipos(r))

    def test_total_que_deja_de_cuadrar(self):
        w = self.proyecto()
        w.edit('PRICING', [{'code': 'IND', 'addr': 'H16', 'content': 150.0}])
        ps = self.recalculado(w, {'PRICING': {'H16': 150.0}})          # la LS1 cambió y H27 no la sigue
        with ps[0], ps[1], ps[2]:
            r = CTL.controlar(w)
        totales = [x for x in r['items'] if x['tipo'] == 'total']
        self.assertEqual(sorted(c for x in totales for c in x['celdas']), ['PRICING!H16', 'PRICING!H27'])
        self.assertTrue(all(x['nivel'] == 'bloqueo' for x in totales))

    def test_un_total_que_ya_no_cuadraba_es_informacion(self):
        r = CTL.controlar(self.proyecto(total_ok=False))
        self.assertEqual(self.tipos(r, 'bloqueo'), [])
        self.assertIn('total_previo', self.tipos(r, 'info'))
        self.assertEqual(r['estado'], 'validado')

    def test_vinculo_nuevo_a_un_archivo_roto(self):
        w = self.proyecto()
        w.edit('PRICING', [{'code': 'BLQ', 'addr': 'B2', 'content': "=[7]LS1!G246"}])
        r = CTL.controlar(w)
        x = next(x for x in r['items'] if x['tipo'] == 'vinculo_nuevo')
        self.assertEqual((x['nivel'], x['mdc'], x['celdas']), ('advertencia', 'BLQ', ['PRICING!B2']))

    def test_un_control_que_falla_se_informa_y_los_demas_siguen(self):
        w = self.proyecto()
        with patch.object(CTL.Control, 'totales', side_effect=RuntimeError('falla de prueba')):
            r = CTL.controlar(w)
        self.assertEqual([x['mdc'] for x in r['items'] if x['tipo'] == 'no_revisado'], ['BLQ', 'IND'])
        self.assertEqual(r['estado'], 'con_advertencias')

    def test_anexo_distinto_de_su_mdc(self):
        w = self.proyecto()
        bloque = {'code': 'IND', 'alias': 'Indep', 'hoja': '02_Servicios', 'filas': '8-42', 'celdas': 3, 'error': None,
                  'situacion': 'al_dia', 'manuales': 0, 'lineas': [[8, 'RFP-01', 1, 2, 1.0], [9, 'RFP-02', 1, 2, 1.0]]}
        with patch('app.archivos.listar', return_value={'anexos': ['Anexo_7.xlsx']}), \
                patch('app.anexo_vivo.AnexoVivo.estado', return_value={'bloques': [bloque]}):
            r = CTL.controlar(w)
        x = next(x for x in r['items'] if x['tipo'] == 'anexo_distinto')
        self.assertEqual((x['nivel'], x['n'], x['celdas']), ('advertencia', 3, ['02_Servicios!H8', '02_Servicios!H9']))

    def test_deja_constancia(self):
        w = self.proyecto()
        CTL.controlar(w, guardar=True, motivo='Descargar')
        h = w._load_json(CTL.HIST_JSON, [])
        self.assertEqual((len(h), h[-1]['motivo'], h[-1]['estado']), (1, 'Descargar', 'validado'))



class Corregir(Base):
    def test_reponer_formulas(self):
        w = self.proyecto()
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'Q3', 'content': 7}, {'code': 'IND', 'addr': 'Q4', 'content': 8}])
        r = CTL.corregir(w, 'reponer', 'IND', 'formula_a_valor')
        self.assertTrue(r['editado'])
        self.assertEqual([w.contenido_actual('IND', 'Dimensionamiento', a) for a in ('Q3', 'Q4')], ['=F3*10', '=F4*10'])
        self.assertIn('Control de salida: reponer', w.journal[-1]['label'])          # queda en el Registro
        self.assertNotIn('formula_a_valor', self.tipos(CTL.controlar(w)))

    def test_a_proposito_deja_de_avisar_mientras_siga_igual(self):
        w = self.proyecto()
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'Q3', 'content': 7}])
        CTL.corregir(w, 'aceptar', 'IND', 'formula_a_valor')
        r = CTL.controlar(w)
        self.assertNotIn('formula_a_valor', self.tipos(r))
        self.assertEqual(next(x for x in r['items'] if x['tipo'] == 'aceptadas')['celdas'], ['Dimensionamiento!Q3'])
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'Q3', 'content': 9}])      # cambió: vuelve a avisar
        self.assertIn('formula_a_valor', self.tipos(CTL.controlar(w)))
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'Q3', 'content': 7}])
        self.assertNotIn('formula_a_valor', self.tipos(CTL.controlar(w)))
        CTL.corregir(w, 'olvidar', 'IND')
        self.assertIn('formula_a_valor', self.tipos(CTL.controlar(w)))

    def test_error_nuevo_trae_su_causa_y_se_deshace(self):
        w = self.proyecto()
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'F3', 'content': 'x'}, {'code': 'IND', 'addr': 'F6', 'content': 4}])
        ps = self.recalculado(w, {'Dimensionamiento': {'Q3': '#VALUE!', 'R3': '#VALUE!'}})
        with ps[0], ps[1], ps[2]:
            e = next(x for x in CTL.controlar(w)['items'] if x['tipo'] == 'errores')
            self.assertEqual((e['n'], e['causas'], e['n_causas']), (2, ['Dimensionamiento!F3'], 1))   # F6 no tiene que ver
            r = CTL.corregir(w, 'deshacer', 'IND', 'errores')
        self.assertTrue(r['editado'])
        self.assertEqual(w.contenido_actual('IND', 'Dimensionamiento', 'F3'), 2)
        self.assertEqual(w.contenido_actual('IND', 'Dimensionamiento', 'F6'), 4)

    def test_total_roto_trae_la_formula_editada(self):
        w = self.proyecto()
        w.edit('PRICING', [{'code': 'IND', 'addr': 'H27', 'content': '=1'}, {'code': 'IND', 'addr': 'H16', 'content': 150.0},
                           {'code': 'IND', 'addr': 'D13', 'content': 50.0, 'sheet': 'INCOMES DETAIL'}])
        ps = self.recalculado(w, {'PRICING': {'H27': 1, 'H16': 150.0}, 'INCOMES DETAIL': {'D13': 50.0}})
        with ps[0], ps[1], ps[2]:
            r = CTL.controlar(w)
            t = next(x for x in r['items'] if x['tipo'] == 'total' and x['celdas'] == ['PRICING!H27'])
            self.assertEqual(t['causas'], ['PRICING!H27'])          # los datos editados (H16, D13) no rompen una suma
            CTL.corregir(w, 'deshacer', 'IND', 'total')
        self.assertEqual(w.contenido_actual('IND', 'PRICING', 'H27'), 5500.0)

    def test_actualizar_anexo(self):
        w = self.proyecto()
        with patch('app.anexo_vivo.AnexoVivo.actualizar', return_value={'ok': True, 'celdas': 4, 'hechos': [{'code': 'IND'}], 'omitidos': []}) as m:
            r = CTL.corregir(w, 'anexo', 'IND')
        m.assert_called_once_with(['IND'])
        self.assertIn('4 celda(s)', r['mensaje'])

    def test_lo_desconocido_no_hace_nada(self):
        w = self.proyecto()
        with self.assertRaises(ValueError):
            CTL.corregir(w, 'borrar_todo', 'IND')
        with self.assertRaises(ValueError):
            CTL.corregir(w, 'reponer', 'XYZ')
        with self.assertRaises(ValueError):
            CTL.corregir(w, 'deshacer', 'IND', 'formula_a_valor')


class Vinculo(Base):
    """Bloques tiene un vínculo a una versión vieja del Indep; una fórmula editada lo usa."""
    IND = 'MdC_DesarrolloServicios_BBVA_Independiente_R3.xlsx'
    BLQ = 'MdC_DesarrolloServicios_BBVA_Bloques_R3.xlsx'
    VIEJO = 'MdC_DesarrolloServicios_BBVA_Independiente_R2.xlsx'

    def setUp(self):
        from test_traer_formulas import vincular
        self.w = self.proyecto(antes=lambda d: vincular(d / self.BLQ, [(self.VIEJO, {'PRICING': {'H16': 90.0}})]))
        self.w.edit('Dimensionamiento', [{'code': 'BLQ', 'addr': 'B2', 'content': '=[1]PRICING!H16*2'}])

    def test_apuntar_al_mdc_del_proyecto(self):
        x = next(x for x in CTL.controlar(self.w)['items'] if x['tipo'] == 'vinculo_nuevo')
        self.assertEqual(x['celdas'], ['Dimensionamiento!B2'])
        r = CTL.corregir(self.w, 'apuntar', 'BLQ')
        self.assertTrue(r['editado'], r['mensaje'])
        self.assertEqual(self.w.contenido_actual('BLQ', 'Dimensionamiento', 'B2'), '=[2]PRICING!H16*2')
        self.assertEqual(V.guardados(self.w, 'BLQ')[2]['de'], 'IND')
        self.assertNotIn('vinculo_nuevo', self.tipos(CTL.controlar(self.w)))

    def test_vinculo_a_proposito(self):
        CTL.corregir(self.w, 'aceptar', 'BLQ', 'vinculo_nuevo')
        self.assertNotIn('vinculo_nuevo', self.tipos(CTL.controlar(self.w)))


class Reporte(Base):
    def test_libro_aparte_con_todas_las_celdas(self):
        w = self.proyecto()
        w.edit('Dimensionamiento', [{'code': 'IND', 'addr': f'Q{r}', 'content': r} for r in range(3, 8)])
        r = CTL.controlar(w, completo=True)
        ruta = Path(tempfile.mkdtemp()) / 'control.xlsx'
        CTL.reporte_xlsx(r, ruta, {'IND': 'salida_IND.xlsx'})
        wb = openpyxl.load_workbook(ruta)
        self.assertEqual(wb.sheetnames, ['Resumen', 'Hallazgos', 'Celdas'])
        self.assertEqual(wb['Resumen']['B4'].value, 'No validada (hay bloqueos)')
        celdas = [(f.value, a.value) for _n, _m, f, a, _q in wb['Celdas'].iter_rows(min_row=2)]
        self.assertTrue({('Dimensionamiento', f'Q{r}') for r in range(3, 8)} <= set(celdas))
        self.assertNotIn('_todas', CTL.controlar(w)['items'][0])                        # la pantalla, sin las listas


if __name__ == '__main__':
    unittest.main()
