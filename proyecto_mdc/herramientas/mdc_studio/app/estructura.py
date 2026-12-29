"""Estructura del Integral en el proyecto: herramientas/estructura_integral.py medido sobre los MdC de la app, con caché.

Reemplaza la lista fija revisar_libro.T123_CORRIDAS en la palanca FTE, la propagación y Traer fórmulas.
- del_proyecto(ws): el Integral del proyecto contra su Indep, en los archivos tal como se subieron. La estructura es
  del libro: editar valores en la app no la cambia (y si se midiera con las ediciones, propagar muchas celdas del Indep
  cambiaría su forma y el Integral dejaría de calzar). Se mide en ~0,1 s y se guarda mientras no cambien los archivos.
- de_celdas(ws, celdas): un Integral de afuera (archivo «para comparar» o retirado) contra el Indep del proyecto.
- k_celda(est, code, hoja, fila, col): corrimiento de una celda de ese MdC respecto del Indep. 0 = alineada;
  None = sin demostrar (quien escribe debe bloquear).
Sin Indep o sin Integral en el proyecto no hay con qué medir: devuelve None y toda celda del Integral desde la M
queda sin demostrar.

calce(ws, origen, destino, hoja): identidad estructural de fila y columna entre la misma hoja de dos MdC
(herramientas/propagacion.py), para la propagación. También sobre los archivos originales, guardado por su hash.
"""
import os
import sys
import threading

HERR = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))
if HERR not in sys.path:
    sys.path.insert(0, HERR)
import estructura_integral as EI  # noqa: E402
import propagacion as PR  # noqa: E402

HOJA = 'Dimensionamiento'
_cache, _lock = {}, threading.Lock()


def _contenidos(ws, code):
    """Dimensionamiento de ese MdC en el archivo original. -> ({celda: contenido}, firma del archivo)"""
    m = ws.by_code(code)
    if not m:
        return {}, None
    return {a: e[0] for a, e in (ws._sheet(m, HOJA) or {}).items()}, m['hash']


def del_proyecto(ws):
    if 'IND' not in ws.codes or 'T123' not in ws.codes:
        return None
    (ind, fi), (t, ft) = _contenidos(ws, 'IND'), _contenidos(ws, 'T123')
    clave = ('proyecto', fi, ft)
    with _lock:
        if clave in _cache:
            return _cache[clave]
    est = EI.medir(ind, t)
    with _lock:
        if len(_cache) > 20:
            _cache.clear()
        _cache[clave] = est
    return est


def de_celdas(ws, celdas):
    """celdas: {celda: contenido} del Dimensionamiento de un Integral que no es el del proyecto."""
    if 'IND' not in ws.codes:
        return None
    return EI.medir(_contenidos(ws, 'IND')[0], celdas)


def k_celda(est, code, hoja, fila, col):
    """Corrimiento de la celda (fila, col) de ese MdC respecto del Indep, en columnas del propio MdC."""
    if code != 'T123' or hoja != HOJA or col < EI.COL_M:
        return 0
    return est.k_integral(fila, col) if est is not None else None


_lineas = {}                                               # (hash, hoja) -> firmas de la hoja (PR.lineas)


def _lineas_de(ws, code, hoja):
    m = ws.by_code(code)
    clave = (m['hash'], hoja)
    with _lock:
        if clave in _lineas:
            return _lineas[clave]
    x = PR.lineas({a: e[0] for a, e in (ws._sheet(m, hoja) or {}).items()})
    with _lock:
        if len(_lineas) > 400:                             # 300 hojas firmadas (50 × 6 MdC) retienen ≈ 105 MB
            _lineas.clear()
        _lineas[clave] = x
    return x


def calce(ws, origen, destino, hoja):
    """PR.Calce entre esa hoja del origen y la del destino (en sus archivos originales). None si falta la hoja."""
    for c in (origen, destino):
        if c not in ws.meta.get(hoja, {}).get('present', []):
            return None
    return PR.Calce(_lineas_de(ws, origen, hoja), _lineas_de(ws, destino, hoja))


def resumen(ws):
    """Para mostrar: {'texto', 'alineada', 'corridas', 'sin_demostrar'} o None si el proyecto no tiene los dos MdC."""
    est = del_proyecto(ws)
    if est is None:
        return None
    return {'texto': est.texto(), **est.resumen()}
