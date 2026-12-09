"""Modo equipo: usuarios, sesión firmada y freno a intentos fallidos (app/acceso.py)."""
import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app.acceso import Acceso, es_local  # noqa: E402


class AccesoTests(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory()
        self.a = Acceso(self.t.name)

    def tearDown(self):
        self.t.cleanup()

    def test_clave_no_se_guarda_en_claro(self):
        self.a.guardar_usuario('Ana', 'secreta-1')
        txt = (Path(self.t.name) / 'usuarios.json').read_text(encoding='utf-8')
        self.assertNotIn('secreta-1', txt)
        self.assertTrue(self.a.verificar('Ana', 'secreta-1'))
        self.assertFalse(self.a.verificar('Ana', 'otra'))
        self.assertFalse(self.a.verificar('Nadie', 'secreta-1'))

    def test_sesion_firmada(self):
        self.a.guardar_usuario('Ana', 'secreta-1')
        tok = self.a.emitir('Ana')
        self.assertEqual(self.a.leer_sesion(tok), 'Ana')
        self.assertIsNone(self.a.leer_sesion(tok[:-3] + 'abc'))           # alterada
        self.assertIsNone(Acceso(tempfile.mkdtemp()).leer_sesion(tok))      # otro secreto
        self.a.guardar_usuario('Ana', 'nueva-clave')                        # cambiar la clave cierra sesiones
        self.assertIsNone(self.a.leer_sesion(tok))
        tok = self.a.emitir('Ana')
        self.a.borrar_usuario('Ana')
        self.assertIsNone(self.a.leer_sesion(tok))

    def test_freno_a_intentos(self):
        self.a.guardar_usuario('Ana', 'secreta-1')
        for _ in range(5):
            self.assertFalse(self.a.verificar('Ana', 'x', ip='10.0.0.9'))
        with self.assertRaises(PermissionError):
            self.a.verificar('Ana', 'secreta-1', ip='10.0.0.9')
        self.assertTrue(self.a.verificar('Ana', 'secreta-1', ip='10.0.0.8'))   # otra IP no queda bloqueada

    def test_validaciones(self):
        with self.assertRaises(ValueError):
            self.a.guardar_usuario('A', 'secreta-1')
        with self.assertRaises(ValueError):
            self.a.guardar_usuario('Ana', '123')
        self.assertTrue(es_local('127.0.0.1') and es_local('::1') and not es_local('192.168.1.5'))
        self.assertIn('secreto', json.loads((Path(self.t.name) / 'usuarios.json').read_text(encoding='utf-8')))


if __name__ == '__main__':
    unittest.main()
