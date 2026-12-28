"""Comparar lado a lado: un MdC del proyecto (izquierda, editable, con sus ediciones) contra otro libro (derecha): otro
MdC del proyecto, un archivo «para comparar» o uno retirado. Celda por celda de la hoja que se ve, en vivo.

Tipos de diferencia (lo que la grilla pinta en los dos lados):
  f  fórmula o dato distinto            v  mismo contenido, otro valor guardado (lo mueve otra celda)
  a  solo en el de la izquierda         b  solo en el de la derecha
Los vínculos externos se comparan por el MdC al que apuntan (o el nombre del archivo), no por su número [n]: cada libro
numera los suyos. Un vínculo al libro del otro lado cuenta como referencia local: en EU+Can «=[Indep]LS1!G246» es la
misma celda que «=LS1!G246» en el Indep (los MdC siguen al maestro por vínculo). Nada se escribe.
"""
import os
import re
import threading

from openpyxl.utils import column_index_from_string as CI

from . import archivos as AR
from . import comparar as CMP

VINC = re.compile(r'\[(\d+)\]')
_cache = {}
_lock = threading.Lock()


def _mapa_vinculos(path):
    """{n: nombre corto del destino}: el código del MdC si se reconoce (IND, B12…), si no el nombre del archivo."""
    try:
        clave = (path, os.path.getmtime(path))
    except OSError:
        return {}
    with _lock:
        if clave in _cache:
            return _cache[clave]
    try:
        crudo = CMP._vinculos(path)
    except Exception:                                    # noqa: BLE001 (sin vínculos legibles: se compara tal cual)
        crudo = {}
    out = {n: (AR._escenario_de(None, f or '') or (f or '?').lower()) for n, f in crudo.items()}
    with _lock:
        _cache[clave] = out
    return out


def normal(c, vmap, quitar=None):
    """Contenido comparable: fórmulas con los vínculos por destino y escritas igual; números sin «.0».
    quitar: código del libro del otro lado; sus vínculos quedan como referencias locales."""
    if isinstance(c, dict):
        c = c.get('array')
    if c is None or c == '':
        return None
    if isinstance(c, str) and c.startswith('='):
        if '[' in c:
            c = VINC.sub(lambda m: '[' + str(vmap.get(int(m.group(1)), m.group(1))) + ']', c)
            c = CMP._norm_formula(c)
            return c.replace('[' + quitar.upper() + ']', '') if quitar else c
        return CMP._norm_formula(c)
    if isinstance(c, float) and c.is_integer():
        return int(c)
    return c


def _valor(v):
    return None if v == '' else v


def diferencias(ws, visor, code, otro, sheet):
    """code: MdC del proyecto (izquierda). otro: 'code:B12' (otro MdC del proyecto) o 'mdc:…' / 'cmp:…' / 'ret:…'.
    -> {'celdas': [[celda, tipo], …] por fila y columna, 'n': {tipo: cantidad}, 'hoja_en_otro': bool}"""
    if code not in ws.codes:
        raise ValueError('Ese MdC no está en el proyecto.')
    if otro.startswith('code:') or (otro.startswith('mdc:') and _code_de(ws, otro)):
        c2 = otro[5:] if otro.startswith('code:') else _code_de(ws, otro)
        if c2 not in ws.codes:
            raise ValueError('Ese MdC no está en el proyecto.')
        izq = _lado_proyecto(ws, code, sheet, c2)
        der = _lado_proyecto(ws, c2, sheet, code)
    else:
        path = CMP.ruta(ws, otro)
        c2 = AR._escenario_de(ws, path)
        izq = _lado_proyecto(ws, code, sheet, c2 if c2 != code else None)
        datos = visor._datos(path)
        if sheet not in datos:
            return {'celdas': [], 'n': {}, 'hoja_en_otro': False}
        vmap = _mapa_vinculos(path)
        q = code if c2 != code else None
        der = {a: (normal(c, vmap, q), _valor(v)) for a, (c, v) in datos[sheet]['cells'].items()}
    if izq is None:
        return {'celdas': [], 'n': {}, 'hoja_en_otro': der is not None}
    if der is None:
        return {'celdas': [], 'n': {}, 'hoja_en_otro': False}
    out = []
    for a in set(izq) | set(der):
        ci, vi = izq.get(a, (None, None))
        cd, vd = der.get(a, (None, None))
        if ci is None and cd is None:
            continue                                     # solo valores sueltos (p. ej. caché de una fórmula vacía)
        if ci is None:
            t = 'b'
        elif cd is None:
            t = 'a'
        elif not CMP._igual(ci, cd):
            t = 'f'
        elif vi is not None and vd is not None and not CMP._igual(vi, vd):
            t = 'v'
        else:
            continue
        out.append([a, t])
    pos = lambda a: (int(re.sub(r'\D', '', a)), CI(re.sub(r'\d', '', a)))
    out.sort(key=lambda x: pos(x[0]))
    n = {}
    for _, t in out:
        n[t] = n.get(t, 0) + 1
    return {'celdas': out, 'n': n, 'hoja_en_otro': True}


def _code_de(ws, fid):
    p = CMP.ruta(ws, fid)
    m = next((m for m in ws.mdcs if os.path.abspath(m['path']) == os.path.abspath(p)), None)
    return m['code'] if m else None


def _lado_proyecto(ws, code, sheet, quitar=None):
    """{celda: (contenido normalizado, valor)} de un MdC del proyecto con sus ediciones (None si no tiene esa hoja).
    Un valor sin recalcular (editado o que depende de una edición) queda en None: no se compara."""
    if code not in ws.meta.get(sheet, {}).get('present', []):
        return None
    u = ws.unified(sheet)
    i = ws.codes.index(code)
    vmap = _mapa_vinculos(ws.by_code(code)['path'])
    out = {}
    for a, row in u['cells'].items():
        c, v, fl = row[i]
        if c is None and v is None:
            continue
        out[a] = (normal(c, vmap, quitar), None if fl & 6 else _valor(v))
    return out

