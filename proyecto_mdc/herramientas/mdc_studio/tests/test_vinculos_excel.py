"""Recálculo con Excel de libros con vínculos externos y x15ac:absPath de otra carpeta. Libros sintéticos.

Caso real (Integral, 2026-12-06): PARAMETERS!L229 = [24]PARAMETERS!$L$229 quedaba en #REF! tras CalculateFull y
arrastraba ~3.000 errores; quitando absPath de la copia se conserva la caché. Con libros sintéticos Excel no
reproduce el fallo (sí lo hace con el libro real), así que la prueba con Excel solo protege que el recálculo siga
conservando el valor en caché de un vínculo relativo inexistente.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_vinculos_excel.py
"""
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import xlsx_io  # noqa: E402
from app.model import Workspace  # noqa: E402

ABS = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
       '<mc:Choice Requires="x15ac"><x15ac:absPath url="C:\\Users\\otro\\Downloads\\MG25\\" '
       'xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent>')


class SinRutaAbsoluta(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix='mdc_abs_')
        self.src = os.path.join(self.tmp, 'a.xlsx')
        wb = openpyxl.Workbook(); wb.active['A1'] = 7; wb.save(self.src)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _con_abs(self):
        con = os.path.join(self.tmp, 'con_abs.xlsx')
        with zipfile.ZipFile(self.src) as zi, zipfile.ZipFile(con, 'w', zipfile.ZIP_DEFLATED) as zo:
            for it in zi.infolist():
                d = zi.read(it.filename)
                if it.filename == 'xl/workbook.xml':
                    d = d.replace(b'<workbookPr', ABS.encode() + b'<workbookPr', 1)
                zo.writestr(it, d)
        return con

    def test_quita_la_marca_y_conserva_lo_demas(self):
        con = self._con_abs()
        dst = os.path.join(self.tmp, 'copia.xlsx')
        self.assertTrue(xlsx_io.sin_ruta_absoluta(con, dst))
        with zipfile.ZipFile(con) as a, zipfile.ZipFile(dst) as b:
            self.assertEqual(a.namelist(), b.namelist())
            self.assertNotIn(b'absPath', b.read('xl/workbook.xml'))
            for n in a.namelist():
                if n != 'xl/workbook.xml':
                    self.assertEqual(a.read(n), b.read(n), n)
        self.assertEqual(openpyxl.load_workbook(dst).active['A1'].value, 7)

    def test_sin_marca_no_escribe(self):
        dst = os.path.join(self.tmp, 'copia.xlsx')
        self.assertFalse(xlsx_io.sin_ruta_absoluta(self.src, dst))
        self.assertFalse(os.path.exists(dst))


@unittest.skipUnless(Workspace.excel_disponible(), 'requiere Excel con pywin32')
class RecalculoConVinculoRelativo(unittest.TestCase):
    def test_conserva_el_valor_en_cache(self):
        tmp = tempfile.mkdtemp(prefix='mdc_vinc_')
        try:
            ori, mov, out = (os.path.join(tmp, d) for d in ('ori', 'mov', 'out'))
            for d in (ori, mov, out):
                os.makedirs(d)
            xl = Workspace._excel_app()
            try:
                b = xl.Workbooks.Add(); b.Worksheets(1).Name = 'PARAMETERS'; b.Worksheets(1).Range('L229').Value = 0.125
                b.SaveAs(os.path.join(ori, 'fuente.xlsx'), 51)
                a = xl.Workbooks.Add(); a.Worksheets(1).Range('A1').Formula = '=[fuente.xlsx]PARAMETERS!$L$229'
                a.Worksheets(1).Range('A2').Formula = '=A1*2'
                a.SaveAs(os.path.join(ori, 'modelo.xlsx'), 51)
                a.Close(SaveChanges=False); b.Close(SaveChanges=False)
                shutil.copy(os.path.join(ori, 'modelo.xlsx'), mov)     # absPath queda en «ori», que luego desaparece
                shutil.rmtree(ori)
                Workspace._recalc_excel(os.path.join(mov, 'modelo.xlsx'), os.path.join(out, 'modelo.xlsx'), xl)
            finally:
                xl.Quit()
            ws = openpyxl.load_workbook(os.path.join(out, 'modelo.xlsx'), data_only=True).active
            self.assertEqual(ws['A1'].value, 0.125)
            self.assertEqual(ws['A2'].value, 0.25)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == '__main__':
    unittest.main()
