"""Endpoints async con trabajo sincrónico (app/hilos.py): no detienen el servidor, conservan quién pide y sus errores.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_hilos.py
"""
import asyncio
import sys
import time
import unittest
from pathlib import Path

from fastapi import HTTPException

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app.acceso import USUARIO  # noqa: E402
from app.hilos import en_hilo  # noqa: E402


@en_hilo
async def lento(seg):
    time.sleep(seg)                                       # trabajo sincrónico, como guardar una versión
    return USUARIO.get()


@en_hilo
async def con_error():
    raise HTTPException(409, 'ocupado')


class EnHilo(unittest.TestCase):
    def test_el_bucle_sigue_atendiendo_mientras_trabaja(self):
        async def main():
            USUARIO.set('ana')
            tarea = asyncio.create_task(lento(0.8))
            huecos, t = [], time.perf_counter()
            for _ in range(10):                            # otro «pedido» que necesita el bucle cada 50 ms
                await asyncio.sleep(0.05)
                ahora = time.perf_counter(); huecos.append(ahora - t); t = ahora
            return await tarea, max(huecos)
        quien, hueco = asyncio.run(main())
        self.assertEqual(quien, 'ana')                    # el usuario del pedido pasa al hilo
        self.assertLess(hueco, 0.3)                       # sin en_hilo, un hueco de ~0,8 s

    def test_los_errores_llegan_igual(self):
        with self.assertRaises(HTTPException) as e:
            asyncio.run(con_error())
        self.assertEqual(e.exception.status_code, 409)


if __name__ == '__main__':
    unittest.main()
