"""Subida de archivos: rutas demasiado largas para Windows y nombres con tildes descompuestas (libros sintéticos)."""
import io
import os
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import archivos  # noqa: E402
from app.model import Workspace  # noqa: E402


def libro_bytes():
    wb = openpyxl.Workbook()
    wb.active.title = 'Hoja'
    wb.active['A1'] = 1
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class SubirTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)

    @unittest.skipUnless(os.name == 'nt', 'el límite de 260 caracteres es de Windows')
    def test_ruta_larga_da_error_claro_y_no_escribe(self):
        hondo = Path(self.temp.name) / ('carpeta_muy_adentro_' * 7)
        w = Workspace(str(hondo))
        nombre = 'MdC_DesarrolloServicios_2026_v4.0-2_BBVA_01122026_Ver2.0_Combinación_Canales+Infra_Mg25.xlsx'
        with self.assertRaises(ValueError) as cm:
            archivos.recibir(w, [(nombre, io.BytesIO(libro_bytes()))])
        self.assertIn('caracteres', str(cm.exception))
        self.assertEqual(os.listdir(w.orig_dir), [])

    def test_tilde_descompuesta_se_guarda_compuesta(self):
        w = Workspace(self.temp.name)
        nfd = 'Combinación_apoyo.xlsx'
        r = archivos.recibir(w, [(nfd, io.BytesIO(libro_bytes()))])
        self.assertEqual(r['recibidos'][0]['file'], 'Combinación_apoyo.xlsx')
        self.assertIn('Combinación_apoyo.xlsx', os.listdir(w.orig_dir))


class EliminarTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.w = Workspace(self.temp.name)

    def subir(self, nombre, comparar=False):
        archivos.recibir(self.w, [(nombre, io.BytesIO(libro_bytes()))], comparar=comparar)

    def test_eliminar_del_espacio_de_trabajo_borra_sin_respaldo(self):
        self.subir('apoyo.xlsx')
        r = archivos.eliminar(self.w, 'apoyo.xlsx')
        self.assertGreater(r['bytes'], 0)
        self.assertFalse(r['reindexar'])
        self.assertNotIn('apoyo.xlsx', os.listdir(self.w.orig_dir))
        self.assertEqual(archivos.listar(self.w)['retirados'], [])

    def test_eliminar_de_comparar(self):
        self.subir('otra_version.xlsx', comparar=True)
        archivos.eliminar(self.w, 'otra_version.xlsx', 'comparar')
        self.assertEqual(archivos.listar(self.w)['comparar'], [])

    def test_eliminar_un_retirado_y_su_lote_vacio(self):
        self.subir('apoyo.xlsx')
        lote = archivos.retirar(self.w, 'apoyo.xlsx')['lote']
        lst = archivos.listar(self.w)
        self.assertEqual(lst['retirados_total']['archivos'], 1)
        self.assertGreater(lst['retirados'][0]['bytes'], 0)
        archivos.eliminar(self.w, f'{lote}/apoyo.xlsx', 'retirado')
        self.assertFalse(os.path.exists(os.path.join(self.w.orig_dir, archivos.RETIRADOS, lote)))
        self.assertEqual(archivos.listar(self.w)['retirados_total']['archivos'], 0)

    def test_vaciar_retirados_no_toca_los_actuales(self):
        for n in ('a.xlsx', 'b.xlsx', 'actual.xlsx'):
            self.subir(n)
        archivos.retirar(self.w, 'a.xlsx')
        archivos.retirar(self.w, 'b.xlsx')
        r = archivos.vaciar_retirados(self.w)
        self.assertEqual(r['archivos'], 2)
        self.assertFalse(os.path.exists(os.path.join(self.w.orig_dir, archivos.RETIRADOS)))
        self.assertIn('actual.xlsx', os.listdir(self.w.orig_dir))

    def test_reemplazar_con_otro_nombre_retira_el_elegido(self):
        self.subir('viejo.xlsx')
        r = archivos.recibir(self.w, [('nuevo.xlsx', io.BytesIO(libro_bytes()))], reemplaza_a='viejo.xlsx')
        self.assertEqual(r['recibidos'][0]['reemplaza'], ['viejo.xlsx'])
        actuales = os.listdir(self.w.orig_dir)
        self.assertIn('nuevo.xlsx', actuales)
        self.assertNotIn('viejo.xlsx', actuales)
        self.assertEqual([x['file'] for x in archivos.listar(self.w)['retirados']], ['viejo.xlsx'])

    def test_reemplazar_en_comparar(self):
        self.subir('v1.xlsx', comparar=True)
        archivos.recibir(self.w, [('v2.xlsx', io.BytesIO(libro_bytes()))], comparar=True, reemplaza_a='v1.xlsx')
        self.assertEqual([x['file'] for x in archivos.listar(self.w)['comparar']], ['v2.xlsx'])
        self.assertEqual([x['file'] for x in archivos.listar(self.w)['retirados']], ['v1.xlsx'])

    def test_no_sale_de_la_carpeta_del_proyecto(self):
        fuera = Path(self.temp.name) / 'fuera.xlsx'
        fuera.write_bytes(libro_bytes())
        for file, donde in (('../fuera.xlsx', 'retirado'), ('20261204_101010/../../fuera.xlsx', 'retirado'),
                            ('..\\fuera.xlsx', 'otro')):
            with self.assertRaises((ValueError, FileNotFoundError)):
                archivos.eliminar(self.w, file, donde)
        self.assertTrue(fuera.exists())
        with self.assertRaises(ValueError):
            archivos.eliminar(self.w, 'notas.txt')


IND = 'MdC_DesarrolloServicios_2026_v4.0-2_BBVA_01122026_Ver2.0_Independiente_Mg25.xlsx'


class ProteccionTests(unittest.TestCase):
    """Lo que pasó con el Indep: se retiró y luego se vació Retirados. Ahora eso no deja al proyecto sin su MdC."""

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.w = Workspace(self.temp.name)

    def poner(self, nombre, lote=None):
        d = os.path.join(self.w.orig_dir, archivos.RETIRADOS, lote) if lote else self.w.orig_dir
        os.makedirs(d, exist_ok=True)
        Path(d, nombre).write_bytes(libro_bytes())

    def test_eliminar_un_mdc_activo_pide_escribir_eliminar(self):
        self.poner(IND)
        with self.assertRaises(ValueError) as cm:
            archivos.eliminar(self.w, IND)
        self.assertIn('ELIMINAR', str(cm.exception))
        self.assertTrue(os.path.exists(os.path.join(self.w.orig_dir, IND)))
        archivos.eliminar(self.w, IND, confirmar='ELIMINAR')
        self.assertFalse(os.path.exists(os.path.join(self.w.orig_dir, IND)))

    def test_vaciar_conserva_la_ultima_copia_de_un_mdc_que_ya_no_esta(self):
        self.poner(IND, '20261201_100000')                 # copia vieja
        self.poner(IND, '20261204_120000')                 # la más reciente: única copia
        self.poner('Anexo 7 Plantilla.xlsx', '20261204_120000')
        self.poner('Anexo 7 Plantilla.xlsx')               # el Anexo sí está en el proyecto: sus respaldos se borran
        self.assertEqual(archivos.unicas(self.w), {f'20261204_120000/{IND}'})
        self.assertEqual([r['unica'] for r in archivos.listar(self.w)['retirados'] if r['file'] == IND], [True, False])
        r = archivos.vaciar_retirados(self.w)
        self.assertEqual(r['archivos'], 2)
        self.assertEqual(r['conservados'], [f'20261204_120000/{IND}'])
        self.assertTrue(os.path.exists(os.path.join(self.w.orig_dir, archivos.RETIRADOS, '20261204_120000', IND)))
        with self.assertRaises(ValueError):                # borrarla a mano también pide ELIMINAR
            archivos.eliminar(self.w, f'20261204_120000/{IND}', 'retirado')
        archivos.eliminar(self.w, f'20261204_120000/{IND}', 'retirado', confirmar='ELIMINAR')
        self.assertEqual(archivos.unicas(self.w), set())

    def test_con_el_mdc_en_el_proyecto_sus_retirados_no_son_unicos(self):
        self.poner(IND)
        self.poner(IND, '20261204_120000')
        self.assertEqual(archivos.unicas(self.w), set())
        self.assertEqual(archivos.vaciar_retirados(self.w)['archivos'], 1)


if __name__ == '__main__':
    unittest.main()
