"""Trabajo pesado fuera del proceso del servidor.

El servidor atiende a todos en un solo proceso de Python: mientras un hilo lee un libro grande con openpyxl (9-12 s
por archivo de ~11 MB), los pedidos de los demás esperan su turno y editar o cambiar de hoja se siente trabado. Lo que
solo lee archivos y devuelve datos (recibe rutas, no el proyecto) corre aquí, en procesos aparte, y el servidor sigue
libre. Si el equipo no permite procesos, corre en el mismo hilo que lo pidió, como antes.

También: ajuste del recolector de basura (gc) para un servidor con grafos de millones de objetos en memoria.
"""
import atexit
import gc
import hashlib
import os
import threading

from . import cachepk

MAX_PROCESOS = 2              # lecturas a la vez; las demás esperan en la cola (cuidando la RAM)
_pool = None
_lock = threading.Lock()


def _ejecutor():
    global _pool
    with _lock:
        if _pool is None:
            from concurrent.futures import ProcessPoolExecutor
            _pool = ProcessPoolExecutor(max_workers=MAX_PROCESOS)
        return _pool


def en_proceso(fn, *args):
    """fn(*args) en un proceso aparte (fn de nivel de módulo; args y resultado, serializables). Bloquea solo al hilo
    que la llama. Sin procesos disponibles, la corre aquí mismo."""
    global _pool
    from concurrent.futures.process import BrokenProcessPool
    try:
        fut = _ejecutor().submit(fn, *args)
    except (BrokenProcessPool, OSError, PermissionError, RuntimeError) as e:
        print('procesos aparte no disponibles, sigo en este hilo:', e)
        with _lock:
            _pool = None
        return fn(*args)
    try:
        return fut.result()
    except BrokenProcessPool as e:                       # el proceso murió (p. ej. sin memoria): se reintenta aquí
        print('el proceso aparte se cerró, sigo en este hilo:', e)
        with _lock:
            _pool = None
        return fn(*args)


def cerrar():
    global _pool
    with _lock:
        if _pool is not None:
            _pool.shutdown(wait=False, cancel_futures=True)
            _pool = None


atexit.register(cerrar)                        # al salir de Python, antes de desmontar los módulos


# ---------------------------------------------------------------------- libros leídos, con caché en disco
VERSION_LIBRO = 1             # subir si cambia lo que devuelve xlsx_io.read_workbook
MAX_CACHE_LIBROS = 30


def clave_libro(path):
    st = os.stat(path)
    base = f'{os.path.abspath(path).lower()}|{st.st_mtime_ns}|{st.st_size}|v{VERSION_LIBRO}'
    return hashlib.md5(base.encode('utf-8')).hexdigest()


def _leer_y_guardar(path, destino):
    """En el proceso aparte: lee el libro y deja el resultado en la caché (el servidor lo levanta de ahí)."""
    from . import xlsx_io
    from .xlsx_io import ruta_larga
    cachepk.guardar(xlsx_io.read_workbook(path), ruta_larga(destino))
    return destino


def leer_libro(path, carpeta_cache):
    """xlsx_io.read_workbook(path), leído en otro proceso la primera vez y luego desde la caché en disco (también
    tras reiniciar la app). La caché se renueva sola si el archivo cambia."""
    os.makedirs(carpeta_cache, exist_ok=True)
    destino = os.path.join(carpeta_cache, clave_libro(path) + '.pkl')
    if os.path.isfile(destino):
        try:
            d = cachepk.leer(destino)
            os.utime(destino)                              # usada: no es la primera en podarse
            return d
        except Exception:                                  # noqa: BLE001 (dañada: se vuelve a leer)
            pass
    en_proceso(_leer_y_guardar, path, destino)
    d = cachepk.leer(destino)
    _podar(carpeta_cache)
    return d


def _podar(carpeta):
    try:
        fs = [os.path.join(carpeta, f) for f in os.listdir(carpeta) if f.endswith('.pkl')]
        for f in sorted(fs, key=os.path.getmtime)[:-MAX_CACHE_LIBROS]:
            os.remove(f)
    except OSError:
        pass


# ---------------------------------------------------------------------- recolector de basura
def ajustar_gc():
    """Menos pasadas del recolector: con los grafos en memoria, cada pasada recorría todo y armar una hoja nueva
    (miles de listas pequeñas) se demoraba hasta 0,8 s más."""
    gc.set_threshold(20000, 20, 50)


def congelar():
    """Tras cargar lo que vive toda la sesión (grafos, índices): el recolector deja de recorrerlo."""
    gc.collect()
    gc.freeze()


def descongelar():
    """Al cambiar de proyecto: lo del proyecto anterior vuelve a poder liberarse."""
    gc.unfreeze()
    gc.collect()
