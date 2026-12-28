"""Nombres elegidos para los archivos de salida (app/nombres_salida.py, Descargar) y edición de muchas celdas
(rellenar con Ctrl+D/Ctrl+R por MdC, operar sobre la selección saltando vacías). Con libros sintéticos.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_nombres_y_seleccion.py
"""
import asyncio
import io
import json
import os
import sys
import tempfile
import time
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import server  # noqa: E402
from app.model import Workspace  # noqa: E402
from app.nombres_salida import nombre_seguro, planificar, reapuntar_vinculos, unicos  # noqa: E402
from test_anexo_edicion import crear_anexo, crear_mdc  # noqa: E402

IND = 'MdC_Independiente_Mg25.xlsx'
BLQ = 'MdC_Bloques_Mg25.xlsx'
ANEXO = 'Anexo_7_Plantilla_Mg25.xlsx'
RELS = 'xl/externalLinks/_rels/externalLink1.xml.rels'


def rels(target):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/'
            'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            f'relationships/externalLinkPath" Target="{target}" TargetMode="External"/></Relationships>')


def con_vinculo(ruta, target):
    """Agrega al libro el rels de un vínculo externo (lo único que mira reapuntar_vinculos)."""
    tmp = str(ruta) + '.tmp'
    with zipfile.ZipFile(ruta) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            if it.filename != RELS:
                zo.writestr(it, zi.read(it.filename))
        zo.writestr(RELS, rels(target))
    os.replace(tmp, ruta)


def destino(ruta_o_bytes):
    with zipfile.ZipFile(ruta_o_bytes) as z:
        import re
        return re.search(r'Target="([^"]*)"', z.read(RELS).decode()).group(1)


class NombreSeguroTests(unittest.TestCase):
    def test_limpia_y_conserva_la_extension(self):
        self.assertEqual(nombre_seguro('Indep final', IND), 'Indep final.xlsx')
        self.assertEqual(nombre_seguro('Indep final.xls', IND), 'Indep final.xlsx')      # la extensión manda el original
        self.assertEqual(nombre_seguro('C:\\x\\..\\a/b:c*?.xlsx', IND), 'bc.xlsx')         # sin carpetas ni prohibidos
        self.assertEqual(nombre_seguro('  ', IND), IND)                                    # vacío = original
        self.assertEqual(nombre_seguro(None, 'Entrega.zip'), 'Entrega.zip')
        self.assertEqual(nombre_seguro('con', IND), '_con.xlsx')                           # nombre reservado de Windows
        self.assertEqual(nombre_seguro('Versión ñ «7»', IND), 'Versión ñ «7».xlsx')

    def test_sin_repetidos_y_mapa(self):
        self.assertEqual(unicos(['a.xlsx', 'A.xlsx', 'a.xlsx']), ['a.xlsx', 'A (2).xlsx', 'a (3).xlsx'])
        finales, mapa = planificar([('mdc:IND', IND), ('mdc:BLQ', BLQ)], {'mdc:IND': 'Final', 'mdc:BLQ': 'final'})
        self.assertEqual(finales, {'mdc:IND': 'Final.xlsx', 'mdc:BLQ': 'final (2).xlsx'})
        self.assertEqual(mapa, {IND.lower(): 'Final.xlsx', BLQ.lower(): 'final (2).xlsx'})


class ReapuntarTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.src = os.path.join(self.tmp.name, BLQ)
        crear_mdc(self.src)

    def test_queda_relativo_sin_carpeta_ni_url(self):
        """Renombrado o no, el vínculo a un MdC de la salida queda solo con el nombre: sin la ruta de SharePoint
        ni la carpeta de Descargas de quien lo armó (Excel la mostraba dentro de la fórmula)."""
        for target, mapa, esperado in (
                (IND, {IND.lower(): 'Indep final.xlsx'}, 'Indep%20final.xlsx'),
                (IND.replace('_', '%5F'), {IND.lower(): 'Indep final.xlsx'}, 'Indep%20final.xlsx'),
                ('file:///C:\\Users\\x\\Downloads\\' + IND, {IND.lower(): IND}, IND),
                ('https://indra365.sharepoint.com/Users/y/Downloads/MG25/' + IND + '?33614330', {IND.lower(): IND}, IND),
                ('../../../Users/y/Downloads/OneDrive%20(1)/' + IND, {IND.lower(): 'Indep ñ.xlsx'}, 'Indep%20ñ.xlsx')):
            con_vinculo(self.src, target)
            b = io.BytesIO()
            self.assertEqual(reapuntar_vinculos(self.src, b, mapa), 1, target)
            self.assertEqual(destino(b), esperado)
            self.assertEqual(destino(self.src), target)                  # el de entrada no cambia

    def test_ya_relativo_no_escribe(self):
        con_vinculo(self.src, IND)
        dst = os.path.join(self.tmp.name, 'x.xlsx')
        self.assertEqual(reapuntar_vinculos(self.src, dst, {IND.lower(): IND}), 0)
        self.assertFalse(os.path.exists(dst))

    def test_vinculo_ajeno_conserva_su_ruta(self):
        ajeno = 'https://indra365.sharepoint.com/sites/X/Requerimientos%20de%20Personal%20VF.xlsx'
        con_vinculo(self.src, ajeno)
        b = io.BytesIO()
        self.assertEqual(reapuntar_vinculos(self.src, b, {IND.lower(): IND}), 0)

    def test_sin_vinculos_al_renombrado_no_escribe(self):
        con_vinculo(self.src, 'Otro libro.xlsx')
        dst = os.path.join(self.tmp.name, 'x.xlsx')
        self.assertEqual(reapuntar_vinculos(self.src, dst, {IND.lower(): 'Indep final.xlsx'}), 0)
        self.assertFalse(os.path.exists(dst))


class Base(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        o = Path(self.temp.name) / 'originales'
        o.mkdir()
        crear_mdc(o / IND)
        crear_mdc(o / BLQ)
        con_vinculo(o / BLQ, IND)                       # Bloques lee el Indep por vínculo, como en el proyecto
        crear_anexo(o / ANEXO)
        self.w = Workspace(self.temp.name)
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()
        self.assertEqual(sorted(self.w.codes), ['BLQ', 'IND'])
        self.orig_blq = o / BLQ


class DescargaConNombresTests(Base):
    def descargar(self, ids, nombres=None, zip_nombre=None):
        from app.descargas import Descargas
        d = Descargas()
        with patch.object(Workspace, 'recalculador', return_value=None), \
                patch.object(Workspace, 'excel_disponible', return_value=False):
            d.iniciar(self.w, ids, ANEXO, None, nombres, zip_nombre)
            t0 = time.time()
            while d.job['running'] and time.time() - t0 < 120:
                time.sleep(.2)
        self.assertIsNone(d.job['error'])
        return d.ruta(d.job['lote']), d

    def test_varios_con_nombres_y_vinculo_al_dia(self):
        z, d = self.descargar(['mdc:IND', 'mdc:BLQ', 'anexo'],
                              {'mdc:IND': 'Indep final', 'anexo': 'Anexo 7 · BBVA'}, 'Entrega 07-12')
        self.assertEqual(os.path.basename(z), 'Entrega 07-12.zip')
        with zipfile.ZipFile(z) as zz:
            informe = [n for n in zz.namelist() if n.startswith('Control_de_salida_')]   # el control, en un libro aparte
            self.assertEqual(len(informe), d.job['control']['estado'] != 'validado')
            self.assertEqual(sorted(set(zz.namelist()) - set(informe)), sorted(['Indep final.xlsx', BLQ, 'Anexo 7 · BBVA.xlsx']))
            self.assertEqual(destino(io.BytesIO(zz.read(BLQ))), 'Indep%20final.xlsx')   # Bloques sigue leyendo al Indep
        self.assertEqual(destino(self.orig_blq), IND)                                  # el original no se tocó
        self.assertTrue(any('vínculos entre los mdc' in a.lower() for a in d.job['avisos']))

    def test_uno_con_nombre(self):
        uno, _ = self.descargar(['mdc:IND'], {'mdc:IND': 'Indep v3.xlsx'})
        self.assertEqual(os.path.basename(uno), 'Indep v3.xlsx')

    def test_sin_nombres_como_siempre(self):
        z, _ = self.descargar(['mdc:IND', 'mdc:BLQ'])
        self.assertTrue(os.path.basename(z).startswith('MdC_editados_'))
        with zipfile.ZipFile(z) as zz:
            self.assertEqual(sorted(zz.namelist()), sorted([IND, BLQ]))
            self.assertEqual(destino(io.BytesIO(zz.read(BLQ))), IND)


class GuardarVersionConNombresTests(Base):
    def test_zip_de_la_version_con_nombres(self):
        v = self.w.save_version('n')
        with patch.object(server, 'WS', self.w):
            r = server.guardar_descargar(v['id'], json.dumps({'IND': 'Indep final'}), 'Mi versión')

        async def leer():
            return b''.join([c async for c in r.body_iterator])
        self.assertIn("filename*=UTF-8''Mi%20versi%C3%B3n.zip", r.headers['content-disposition'])
        with zipfile.ZipFile(io.BytesIO(asyncio.run(leer()))) as zz:
            self.assertEqual(sorted(zz.namelist()), sorted(['Indep final.xlsx', BLQ, 'registro_cambios.csv']))
            self.assertEqual(destino(io.BytesIO(zz.read(BLQ))), 'Indep%20final.xlsx')
        self.assertEqual(destino(v['files']['BLQ']), IND)                               # la versión guardada, igual


class EdicionMultipleTests(Base):
    def editar(self, cambios):
        class Req:
            async def json(self):
                return {'sheet': '02_Servicios', 'label': 'prueba', 'cambios': cambios}
        with patch.object(server, 'WS', self.w), patch.object(server, 'LIB', SimpleNamespace(sincronia=lambda s, e: [])), \
                patch.object(server.AUTO, 'programar', lambda *a, **k: None):
            return asyncio.run(server.editar(Req()))

    def actual(self, code, addr):
        return self.w.contenido_actual(code, '02_Servicios', addr)

    def test_rellenar_ajusta_referencias_en_cada_mdc(self):
        self.editar([{'addr': 'J8', 'texto': '=H8*2', 'ambito': ['BLQ']}])           # BLQ con otra fórmula
        r = self.editar([{'addr': a, 'copiar_de': 'J8', 'ambito': ['IND', 'BLQ']} for a in ('K8', 'K9')])
        self.assertTrue(r['entrada'])
        self.assertEqual(self.actual('IND', 'K8'), '=I8*(1-J8)')                      # a la derecha
        self.assertEqual(self.actual('IND', 'K9'), '=I9*(1-J9)')                      # y abajo
        self.assertEqual(self.actual('BLQ', 'K9'), '=I9*2')                           # cada MdC desde su propia celda

    def test_operar_saltando_vacias(self):
        celdas = ['I8', 'Q8']                                                         # I8 = 0,1 · Q8 vacía
        self.editar([{'addr': a, 'ambito': ['IND'], 'operacion': 'multiplicar', 'operando': 2, 'saltar_vacias': True} for a in celdas])
        self.assertAlmostEqual(self.actual('IND', 'I8'), 0.2)
        self.assertIsNone(self.actual('IND', 'Q8'))
        self.editar([{'addr': 'I9', 'ambito': ['IND'], 'operacion': 'multiplicar', 'operando': 1.1}])
        self.assertEqual(self.actual('IND', 'I9'), 0.11)                              # sin ruido de decimales
        self.editar([{'addr': a, 'ambito': ['IND'], 'operacion': 'sumar', 'operando': 1} for a in celdas])
        self.assertAlmostEqual(self.actual('IND', 'I8'), 1.2)
        self.assertEqual(self.actual('IND', 'Q8'), 1)                                 # sin saltar: vacía cuenta como 0

    def test_formula_en_toda_la_seleccion_se_ajusta(self):
        self.editar([{'addr': a, 'texto': '=H8+1', 'ambito': ['IND'], 'origen': 'R8'} for a in ('R8', 'R9', 'S8')])
        self.assertEqual([self.actual('IND', a) for a in ('R8', 'R9', 'S8')], ['=H8+1', '=H9+1', '=I8+1'])


if __name__ == '__main__':
    unittest.main()
