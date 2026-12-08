"""Caché en disco de MdC Studio: pickles comprimidos con zlib.

Un MdC de ~10 MB dejaba ~120 MB de caché sin comprimir (el grafo de dependencias solo, ~80 MB); comprimida queda en
~20 MB y leerla cuesta unas décimas de segundo más. Lee también la caché vieja sin comprimir (empieza con el byte
0x80 del protocolo de pickle), así que no hace falta reindexar al actualizar.
"""
import os
import pickle
import threading
import zlib

NIVEL = 3


def guardar(obj, ruta):
    """Escribe obj comprimido; atómico (archivo temporal único y os.replace: puede haber otro proceso escribiendo)."""
    datos = zlib.compress(pickle.dumps(obj, protocol=pickle.HIGHEST_PROTOCOL), NIVEL)
    tmp = f'{ruta}.{os.getpid()}.{threading.get_ident()}.tmp'
    with open(tmp, 'wb') as fh:
        fh.write(datos)
    os.replace(tmp, ruta)


def leer(ruta):
    with open(ruta, 'rb') as fh:
        datos = fh.read()
    if datos[:1] == b'\x80':                       # pickle sin comprimir (caché de antes)
        return pickle.loads(datos)
    try:
        return pickle.loads(zlib.decompress(datos))
    except zlib.error as e:
        raise pickle.UnpicklingError(f'caché dañada: {ruta}') from e
