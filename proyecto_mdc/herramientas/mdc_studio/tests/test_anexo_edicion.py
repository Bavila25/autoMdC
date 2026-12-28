"""«Editar en: Anexo» (la edición del MdC pasa al Anexo del proyecto) y la descarga de archivos editados.

Con libros sintéticos (sin datos del cliente). Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_anexo_edicion.py
"""
import os
import sys
import tempfile
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import server  # noqa: E402
from app.anexo_vivo import AnexoVivo  # noqa: E402
from app.model import Workspace  # noqa: E402

FILAS = range(8, 43)


def llenar_servicios(sh, anexo):
    sh['H7'] = 'Fee unitario A1'
    for r in FILAS:
        sh[f'A{r}'] = 'Servicios'
        sh[f'D{r}'] = f'RFP-{r:02d}'
        sh[f'E{r}'] = f'Perfil {r}'
        if anexo:                                       # en el Anexo son valores
            h, i, k, m, o = 1000.0 + r, 0.1, 0.05, 0.02, 0.0
            j = h * (1 - i); l_ = j * (1 - k); n = l_ * (1 - m); p = n * (1 - o)
            for col, v in zip('HIJKLMNOP', (h, i, j, k, l_, m, n, o, p)):
                sh[f'{col}{r}'] = v
            sh[f'G{r}'] = f'=IF(\'08_Dotacion\'!H{r}="","",\'08_Dotacion\'!H{r})'
        else:                                           # en el MdC salen de PRICING
            sh[f'H{r}'] = f'=PRICING!B{r}'
            sh[f'I{r}'] = 0.1
            sh[f'J{r}'] = f'=H{r}*(1-I{r})'


def crear_mdc(ruta):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = 'PRICING'
    for r in range(1, 50):
        p[f'B{r}'] = 1000.0 + r
    wb.create_sheet('Dimensionamiento')['F3'] = 2
    llenar_servicios(wb.create_sheet('02_Servicios'), anexo=False)
    wb.save(ruta)


def crear_anexo(ruta):
    wb = openpyxl.Workbook()
    wb.active.title = '01_Cobertura'
    llenar_servicios(wb.create_sheet('02_Servicios'), anexo=True)
    wb['02_Servicios']['K20'] = '=0.05'                 # una celda con fórmula en el Anexo: no se pisa
    d = wb.create_sheet('08_Dotacion')
    for r in FILAS:
        d[f'A{r}'] = f'RFP-{r:02d}'
    wb.save(ruta)


def valores(ruta, hoja='02_Servicios'):
    wb = openpyxl.load_workbook(ruta, data_only=False)
    return {c.coordinate: c.value for row in wb[hoja].iter_rows() for c in row if c.value is not None}


class EditarEnAnexoTests(unittest.TestCase):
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
        self.assertEqual(self.w.codes, ['IND'])
        self.av = AnexoVivo(self.w)
        self.anexo = self.av.ruta()
        self.antes = valores(self.anexo)

    def editar(self, cambios, sheet='02_Servicios'):
        return self.w.edit(sheet, [{'code': 'IND', 'sheet': sheet, 'addr': a, 'content': v} for a, v in cambios],
                           label='prueba')

    def test_numero_pasa_y_rehace_la_cadena(self):
        e = self.editar([('H9', 2000.0)])
        r = self.av.aplicar_edicion(e)
        v = valores(self.anexo)
        self.assertEqual(v['H9'], 2000.0)
        j = 2000.0 * (1 - 0.1); l_ = j * (1 - 0.05); n = l_ * (1 - 0.02)
        for col, esperado in (('J', j), ('L', l_), ('N', n), ('P', n)):
            self.assertAlmostEqual(v[f'{col}9'], esperado, places=9, msg=col)
        self.assertEqual(r['lineas'][0][:3], ['02_Servicios', 9, 'RFP-09'])
        self.assertEqual(r['celdas'], 5)                 # H, J, L, N, P
        for a in self.antes:                             # todo lo demás, igual
            if not a.endswith('9') or a[0] not in 'HJLNP':
                self.assertEqual(v[a], self.antes[a], a)
        self.assertTrue(any(f.endswith('.xlsx') for _, _, fs in os.walk(os.path.join(self.w.orig_dir, '_retirados'))
                            for f in fs))                # copia de seguridad

    def test_deflactor_rehace_solo_aguas_abajo(self):
        self.av.aplicar_edicion(self.editar([('K10', 0.2)]))
        v = valores(self.anexo)
        self.assertEqual((v['H10'], v['J10']), (self.antes['H10'], self.antes['J10']))
        self.assertAlmostEqual(v['L10'], self.antes['J10'] * 0.8, places=9)
        self.assertAlmostEqual(v['P10'], self.antes['J10'] * 0.8 * 0.98, places=9)

    def test_deshacer_y_rehacer(self):
        e = self.editar([('H9', 2000.0), ('I11', 0.3)])
        self.av.aplicar_edicion(e)
        despues = valores(self.anexo)
        r = self.av.deshacer_edicion(e['id'])
        self.assertEqual(r['tocadas_despues'], [])
        self.assertEqual(valores(self.anexo), self.antes)
        self.av.deshacer_edicion(e['id'], rehacer=True)
        self.assertEqual(valores(self.anexo), despues)
        self.assertIsNone(self.av.deshacer_edicion('otra-edicion'))

    def test_formula_pasa_al_recalcular_y_lo_demas_no_se_toca(self):
        e = self.editar([('H12', '=PRICING!B12*1.05'), ('E13', 'otro perfil'), ('K20', 0.3), ('H5', 7.0)])
        r = self.av.aplicar_edicion(e)
        self.assertEqual(r['al_recalcular'], ['IND'])
        self.assertEqual(r['celdas'], 0)
        self.assertEqual(valores(self.anexo), self.antes)
        self.assertIn('fórmula', ' '.join(o[2] for o in r['omitidas']))   # K20 es fórmula en el Anexo

    def test_valor_ya_editado_en_el_mdc_igual_pasa(self):
        self.editar([('H9', 2000.0)])                    # editado antes, sin «Anexo»
        r = self.av.aplicar_edicion({'id': None, 'label': 'reescribir', 'cells': [
            {'code': 'IND', 'sheet': '02_Servicios', 'addr': 'H9', 'after': 2000.0}]})
        self.assertEqual(valores(self.anexo)['H9'], 2000.0)
        self.assertEqual(r['celdas'], 5)
        self.assertEqual(self.w._load_json('anexo_ediciones.json', {}), {})   # nada que deshacer (el MdC no cambió)

    def descargar(self, ids):
        from app.descargas import Descargas
        d = Descargas()
        d.iniciar(self.w, ids, os.path.basename(self.anexo), server.anexo_auto)
        t0 = time.time()
        while d.job['running'] and time.time() - t0 < 600:
            time.sleep(.3)
        self.assertIsNone(d.job['error'])
        return d.ruta(d.job['lote']), d

    def test_lista_de_descarga(self):
        self.editar([('H9', 2000.0)])
        with patch.object(server, 'WS', self.w):
            items = {i['id']: i for i in server.descargas_lista()['items']}
        self.assertEqual(items['mdc:IND']['cambios'], 1)
        self.assertIn('anexo', items)

    def test_descarga_sin_excel(self):
        self.editar([('H9', 2000.0)])
        self.av.aplicar_edicion(self.w.journal[-1])
        with patch.object(Workspace, 'recalculador', return_value=None),                 patch.object(Workspace, 'excel_disponible', return_value=False):
            uno, d = self.descargar(['mdc:IND'])
            self.assertEqual(os.path.basename(uno), 'MdC_Independiente_Mg25.xlsx')
            self.assertTrue(d.job['avisos'])                                  # avisa que recalcula al abrir
            orig = self.w.by_code('IND')['path']
            with zipfile.ZipFile(orig) as a, zipfile.ZipFile(uno) as b:
                self.assertEqual(sorted(a.namelist()), sorted(b.namelist()))   # mismo paquete
            v = valores(uno)
            self.assertEqual((v['H9'], v['H10']), (2000.0, '=PRICING!B10'))
            self.assertEqual(d.job['control']['estado'], 'bloqueado')            # sin recalcular: no validada
            self.assertTrue(os.path.isfile(d.ruta(d.job['lote'], 'reporte')))   # uno solo: el reporte baja aparte
            varios, d = self.descargar(['mdc:IND', 'anexo'])
            with zipfile.ZipFile(varios) as z:
                informe = [n for n in z.namelist() if n.startswith('Control_de_salida_')]     # varios: va en el .zip
                self.assertEqual(len(informe), d.job['control']['estado'] != 'validado')
                self.assertEqual(sorted(set(z.namelist()) - set(informe)), ['Anexo_7_Plantilla_Mg25.xlsx', 'MdC_Independiente_Mg25.xlsx'])
        from app.descargas import Descargas
        with self.assertRaises(ValueError):
            Descargas().iniciar(self.w, ['mdc:NOEXISTE'], None)

    @unittest.skipUnless(Workspace.excel_disponible(), 'requiere Microsoft Excel (Windows)')
    def test_descarga_recalculada_con_excel(self):
        self.editar([('H9', 2000.0)])
        with patch.object(Workspace, 'soffice_path', return_value=None):        # recalcular con Excel
            uno, _ = self.descargar(['mdc:IND'])
        wb = openpyxl.load_workbook(uno, data_only=True)
        self.assertAlmostEqual(wb['02_Servicios']['J9'].value, 2000.0 * 0.9, places=6)   # =H9*(1-I9) ya calculado
        self.assertAlmostEqual(wb['02_Servicios']['J10'].value, 1010.0 * 0.9, places=6)
        self.assertEqual(openpyxl.load_workbook(uno)['02_Servicios']['J9'].value, '=H9*(1-I9)')  # fórmulas intactas
        self.assertEqual(self.w.codigos_pendientes(), [])                   # la app también quedó al día


if __name__ == '__main__':
    unittest.main()
