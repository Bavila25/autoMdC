"""Endpoints async que hacen trabajo sincrónico, fuera del bucle de eventos del servidor.

FastAPI corre en el bucle de eventos los endpoints `async def`: si dentro se edita, se guarda o se lee un libro sin
`await`, el servidor no atiende a nadie mientras dura (con «Guardar versión», ~4 s sin poder ni desplazar la hoja).
"""
import asyncio
import functools

from fastapi import Request
from starlette.concurrency import run_in_threadpool


def en_hilo(fn):
    """El cuerpo del pedido se lee aquí y el resto del endpoint corre en un hilo del pool. El usuario del pedido
    (contextvar USUARIO) pasa igual; los errores (HTTPException) también."""
    @functools.wraps(fn)
    async def envoltura(*a, **k):
        for v in (*a, *k.values()):
            if isinstance(v, Request):
                await v.body()                             # queda guardado: json() y body() no vuelven a leer
        return await run_in_threadpool(lambda: asyncio.run(fn(*a, **k)))
    return envoltura
