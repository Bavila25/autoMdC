"""Nombres que el usuario elige para los archivos de salida («Guardar versión» y «Descargar»).

- nombre_seguro: quita carpetas y caracteres que Windows no acepta, y conserva la extensión del original
  (un .xlsx sigue siendo .xlsx aunque se borre o cambie la extensión al escribir).
- planificar: nombres finales sin repetidos, más el mapa nombre original → nombre final de todos los archivos.
- reapuntar_vinculos: los MdC se leen entre sí por vínculo externo (los escenarios leen el Indep, el Integral lee
  Can+Inf). Un vínculo a otro archivo de la misma salida pasa a ser relativo: solo el nombre final, sin carpeta.
  Así Excel lo busca en la carpeta donde se dejó la entrega, y la fórmula no arrastra la ruta de quien lo armó
  (https://…sharepoint.com/…/[MdC.xlsx]LS1 o C:\\Users\\…\\Downloads\\[MdC.xlsx]LS1). Con un nombre cambiado,
  apunta además al nombre nuevo.
"""
import os
import re
import zipfile
from urllib.parse import unquote
from xml.sax.saxutils import escape, unescape

PROHIBIDOS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
EXT_CONOCIDAS = re.compile(r'\.(xlsx|xlsm|xlsb|xls|zip|csv)$', re.I)
RESERVADOS = {'CON', 'PRN', 'AUX', 'NUL', *(f'COM{i}' for i in range(1, 10)), *(f'LPT{i}' for i in range(1, 10))}
RELS_VINCULO = re.compile(r'xl/externalLinks/_rels/externalLink\d+\.xml\.rels$')
TARGET = re.compile(rb'Target="([^"]*)"')


def nombre_seguro(pedido, original, largo=150):
    """Nombre de archivo válido en Windows, con la extensión de `original`. Vacío o inválido → el nombre original."""
    base_o, ext_o = os.path.splitext(os.path.basename(original))
    t = str(pedido or '').replace('\\', '/').split('/')[-1]
    t = PROHIBIDOS.sub('', t).strip()
    t = EXT_CONOCIDAS.sub('', t).strip().rstrip('. ').strip()
    if not t:
        t = base_o
    if t.upper() in RESERVADOS:
        t = '_' + t
    return t[:largo] + ext_o


def unicos(nombres):
    """Evita nombres repetidos (Windows no distingue mayúsculas): «x.xlsx», «x (2).xlsx»…"""
    vistos, out = set(), []
    for n in nombres:
        b, e = os.path.splitext(n)
        cand, k = n, 2
        while cand.lower() in vistos:
            cand, k = f'{b} ({k}){e}', k + 1
        vistos.add(cand.lower())
        out.append(cand)
    return out


def planificar(originales, pedidos=None):
    """originales: [(clave, nombre original)]; pedidos: {clave: nombre elegido}.
    -> ({clave: nombre final}, {nombre original en minúsculas: nombre final} de todos, cambien o no)."""
    pedidos = pedidos or {}
    finales = unicos([nombre_seguro(pedidos.get(k), o) for k, o in originales])
    nombres = {k: f for (k, _), f in zip(originales, finales)}
    mapa = {o.lower(): f for (_, o), f in zip(originales, finales)}
    return nombres, mapa


def _relativo(nombre):
    """Nombre de archivo como Excel lo escribe en un vínculo relativo: espacios como %20, acentos tal cual."""
    return nombre.replace('%', '%25').replace(' ', '%20').replace('#', '%23')


def _nuevo_destino(raw, mapa):
    """Destino relativo (solo el nombre final) de un vínculo a un archivo de `mapa`, o None si no es de la salida o
    ya está así. `raw` es el Target tal como está en el XML (con &amp;…, %20, ?versión de SharePoint…)."""
    t = unescape(raw.decode('utf-8'))
    sin_q = t.split('?')[0]
    archivo = re.split(r'[\\/]', sin_q)[-1]
    nuevo = mapa.get(unquote(archivo).lower())
    if nuevo is None:
        return None
    nuevo = _relativo(nuevo)
    if nuevo == t:
        return None
    return escape(nuevo, {'"': '&quot;'}).encode('utf-8')


def reapuntar_vinculos(src, dst, mapa):
    """Copia `src` en `dst` (ruta o archivo abierto) con los vínculos externos a archivos de `mapa` como vínculo
    relativo al nombre final. -> n.º de vínculos cambiados. Si no hay ninguno, no escribe nada y devuelve 0.
    Un archivo que no es un libro .xlsx/.xlsm válido (no es un zip) tampoco se toca: va tal cual."""
    if not mapa:
        return 0
    try:
        zi = zipfile.ZipFile(src)
    except zipfile.BadZipFile:
        return 0
    with zi:
        nuevos = {}
        for n in zi.namelist():
            if not RELS_VINCULO.match(n):
                continue
            data = zi.read(n)
            cambios = 0

            def sub(m):
                nonlocal cambios
                d = _nuevo_destino(m.group(1), mapa)
                if d is None:
                    return m.group(0)
                cambios += 1
                return b'Target="' + d + b'"'
            data2 = TARGET.sub(sub, data)
            if cambios:
                nuevos[n] = (data2, cambios)
        if not nuevos:
            return 0
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=1) as zo:
            for it in zi.infolist():
                zo.writestr(it, nuevos[it.filename][0] if it.filename in nuevos else zi.read(it.filename))
    return sum(c for _, c in nuevos.values())
