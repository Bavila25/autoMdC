"""«Guardar versión» también baja la versión por el navegador (/api/guardar/descargar): un .zip armado en flujo,
sin archivo temporal. Con archivos sintéticos.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_guardar_descarga.py
"""
import asyncio
import io
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from fastapi import HTTPException  # noqa: E402
from app import server  # noqa: E402


async def _leer(resp):
    return b''.join([c async for c in resp.body_iterator])


class GuardarDescargaTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        d = os.path.join(self.tmp.name, '20261207_101500')
        os.makedirs(d)
        self.datos = {'MdC_Independiente.xlsx': os.urandom(3 << 20), 'MdC_Bloques.xlsx': b'PK' + b'x' * 10,
                      'registro_cambios.csv': 'id;celda\n1;A1\n'.encode('utf-8-sig')}
        for n, b in self.datos.items():
            Path(d, n).write_bytes(b)
        files = {'IND': os.path.join(d, 'MdC_Independiente.xlsx'), 'BLQ': os.path.join(d, 'MdC_Bloques.xlsx')}
        self.w = SimpleNamespace(versions=[{'id': '20261207_101500', 'dir': d, 'files': files}])

    def tearDown(self):
        self.tmp.cleanup()

    def test_zip_con_los_mdc_y_el_registro(self):
        with patch.object(server, 'need_ready', lambda: self.w):
            r = server.guardar_descargar('20261207_101500')
        self.assertIn('attachment; filename="MdC_version_20261207_101500.zip"', r.headers['content-disposition'])
        z = zipfile.ZipFile(io.BytesIO(asyncio.run(_leer(r))))
        self.assertIsNone(z.testzip())
        self.assertEqual({n: z.read(n) for n in z.namelist()}, self.datos)

    def test_version_desconocida(self):
        with patch.object(server, 'need_ready', lambda: self.w), self.assertRaises(HTTPException) as cm:
            server.guardar_descargar('../../otra')
        self.assertEqual(cm.exception.status_code, 404)

    def test_guardar_devuelve_el_enlace(self):
        class Req:
            async def body(self):
                return b''
        w = SimpleNamespace(save_version=lambda nota: {'id': '20261207_101500'})
        with patch.object(server, 'need_ready', lambda: w):
            r = asyncio.run(server.guardar(Req()))
        self.assertEqual(r['descarga'], '/api/guardar/descargar?version=20261207_101500')


if __name__ == '__main__':
    unittest.main()
