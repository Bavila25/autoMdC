"""Eliminar un proyecto desde la lista: confirmación, protecciones y borrado de su carpeta."""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.catalogo_proyectos import CatalogoProyectos  # noqa: E402


class EliminarProyecto(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.cat = CatalogoProyectos(self.tmp.name)
        self.a = self.cat.crear('Proyecto A')['id']
        self.b = self.cat.crear('Proyecto B')['id']
        self.cat.seleccionar(self.a)
        carpeta = self.cat.carpeta(self.b)
        (carpeta / 'originales' / 'MdC.xlsx').write_bytes(b'x' * 1000)
        (carpeta / 'journal.json').write_text('[]', encoding='utf-8')

    def tearDown(self):
        self.tmp.cleanup()

    def test_pide_escribir_eliminar(self):
        with self.assertRaises(ValueError):
            self.cat.eliminar(self.b, '')
        with self.assertRaises(ValueError):
            self.cat.eliminar(self.b, 'si')
        self.assertTrue(self.cat.carpeta(self.b).is_dir())

    def test_no_el_abierto_ni_el_principal(self):
        with self.assertRaises(ValueError):
            self.cat.eliminar(self.a, 'ELIMINAR')
        with self.assertRaises(ValueError):
            self.cat.eliminar('principal', 'ELIMINAR')
        with self.assertRaises(ValueError):
            self.cat.eliminar('no-existe', 'ELIMINAR')
        self.assertTrue(self.cat.carpeta(self.a).is_dir())

    def test_borra_carpeta_y_lo_quita_de_la_lista(self):
        carpeta = self.cat.carpeta(self.b)
        r = self.cat.eliminar(self.b, 'eliminar')          # mayúsculas o minúsculas, como en el resto de la app
        self.assertEqual(r['nombre'], 'Proyecto B')
        self.assertGreaterEqual(r['bytes_liberados'], 1000)
        self.assertFalse(carpeta.exists())
        ids = [p['id'] for p in self.cat.listar()]
        self.assertNotIn(self.b, ids)
        self.assertIn(self.a, ids)
        self.assertEqual(self.cat.activo(), self.a)


if __name__ == '__main__':
    unittest.main()
