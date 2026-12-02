"""Gestión de los archivos del espacio de trabajo (workspace/originales).

El usuario decide desde la app qué xlsx sube: los 6 MdC, el Anexo 7 y otros libros de apoyo.
Los archivos viven solo en su equipo (workspace/originales, excluido de git) y nunca se borran:
al reemplazar o retirar uno, el anterior se mueve a originales/_retirados/AAAAMMDD_hhmmss/.
"""
import datetime
import os
import re
import shutil
import zipfile

from . import xlsx_io

EXTS = ('.xlsx', '.xlsm')
RETIRADOS = '_retirados'
COMPARAR = '_comparar'      # versiones para comparar: no entran al libro ni reemplazan a nadie
SUBIENDO = '.subiendo'

# Escenarios esperados del libro (ESTADO §1). Un código de MdC Studio cuenta para el escenario
# si está en la lista (el Independiente puede llegar como IND, IND_1 o IND_MG25 según el nombre).
ESPERADOS = [
    ('IND', 'Independiente', ('IND', 'IND_1', 'IND_MG25')),
    ('BLQ', 'Bloques M01·M02·M03', ('BLQ',)),
    ('B12', 'End User + Canales', ('B12',)),
    ('B13', 'End User + Infra', ('B13',)),
    ('B23', 'Canales + Infra', ('B23',)),
    ('T123', 'Integral', ('T123',)),
]


def _ts():
    return datetime.datetime.now().strftime('%Y%m%d_%H%M%S')


def nombre_seguro(nombre):
    """Valida el nombre que manda el navegador: solo el nombre base, extensión xlsx/xlsm."""
    base = os.path.basename((nombre or '').replace('\\', '/')).strip()
    if not base or base.startswith(('.', '~$')) or base in (RETIRADOS, SUBIENDO, COMPARAR):
        raise ValueError(f'Nombre de archivo no válido: «{nombre}»')
    if not base.lower().endswith(EXTS):
        raise ValueError(f'«{base}»: solo se aceptan archivos .xlsx o .xlsm')
    if re.search(r'[<>:"|?*\x00-\x1f]', base):
        raise ValueError(f'«{base}»: el nombre tiene caracteres no permitidos')
    return base


def clasificar(path):
    """-> {'tipo': 'mdc'|'anexo'|'otro'|'ilegible', 'hojas': n, 'motivo': str}"""
    if not zipfile.is_zipfile(path):
        return {'tipo': 'ilegible', 'hojas': 0, 'motivo': 'no es un libro de Excel (.xlsx/.xlsm)'}
    try:
        hojas = set(xlsx_io.sheet_xml_paths(path))
    except Exception as e:
        return {'tipo': 'ilegible', 'hojas': 0, 'motivo': f'no se pudo leer ({e})'}
    if {'PRICING', 'Dimensionamiento'} <= hojas:
        return {'tipo': 'mdc', 'hojas': len(hojas), 'motivo': ''}
    if {'02_Servicios', '08_Dotacion', '01_Cobertura'} <= hojas:
        return {'tipo': 'anexo', 'hojas': len(hojas), 'motivo': ''}
    if {'Calculo BAU', 'Resumen', 'Toma Datos'} <= hojas:
        return {'tipo': 'dimensionado', 'hojas': len(hojas), 'motivo': 'dimensionado de Mesa de Ayuda (se compara en la vista Comparar)'}
    return {'tipo': 'otro', 'hojas': len(hojas), 'motivo': 'libro de apoyo (no es MdC ni Anexo 7)'}


def _info(path):
    st = os.stat(path)
    return {'file': os.path.basename(path), 'bytes': st.st_size,
            'modificado': datetime.datetime.fromtimestamp(st.st_mtime).isoformat(timespec='seconds')}


def listar(ws):
    """Estado de la carpeta: escenarios esperados, Anexo, otros y retirados."""
    por_archivo = {m['file']: m for m in ws.mdcs}
    files = sorted(f for f in os.listdir(ws.orig_dir)
                   if f.lower().endswith(EXTS) and not f.startswith('~$'))
    registro = {}
    for e in ws.journal:
        for c in e['cells']:
            registro[c['code']] = registro.get(c['code'], 0) + 1
    archivos = []
    for f in files:
        p = os.path.join(ws.orig_dir, f)
        d = _info(p)
        m = por_archivo.get(f)
        if m:
            d.update(tipo='mdc', code=m['code'], name=m['name'], color=m['color'],
                     registro=registro.get(m['code'], 0))
        else:
            d.update(clasificar(p))
            if d['tipo'] == 'mdc':   # recién subido, aún sin indexar
                d['motivo'] = 'pendiente de indexar'
        archivos.append(d)
    escenarios = []
    for code, nombre, alias in ESPERADOS:
        hit = [a for a in archivos if a.get('code') in alias]
        escenarios.append({'code': code, 'name': nombre, 'files': [a['file'] for a in hit],
                           'mdc_code': hit[0]['code'] if hit else None})
    anexos = [a['file'] for a in archivos if a['tipo'] == 'anexo']
    ret_dir = os.path.join(ws.orig_dir, RETIRADOS)
    retirados = []
    if os.path.isdir(ret_dir):
        for lote in sorted(os.listdir(ret_dir), reverse=True)[:20]:
            dl = os.path.join(ret_dir, lote)
            if os.path.isdir(dl):
                for f in sorted(os.listdir(dl)):
                    retirados.append({'lote': lote, 'file': f})
    comparar = []
    cdir = os.path.join(ws.orig_dir, COMPARAR)
    if os.path.isdir(cdir):
        for f in sorted(os.listdir(cdir)):
            if f.lower().endswith(EXTS):
                d = _info(os.path.join(cdir, f))
                d.update(clasificar(os.path.join(cdir, f)))
                d['escenario'] = _escenario_de(ws, f) if d['tipo'] == 'mdc' else None
                comparar.append(d)
    return {'carpeta': ws.orig_dir, 'archivos': archivos, 'escenarios': escenarios,
            'anexos': anexos, 'retirados': retirados, 'comparar': comparar,
            'completo': all(e['files'] for e in escenarios) and bool(anexos)}


def _retirar(ws, file, lote):
    src = os.path.join(ws.orig_dir, file)
    dst_dir = os.path.join(ws.orig_dir, RETIRADOS, lote)
    os.makedirs(dst_dir, exist_ok=True)
    shutil.move(src, os.path.join(dst_dir, file))


def _escenario_de(ws, path):
    """Código de escenario esperado que tendría este archivo según su nombre (o None)."""
    from .model import KNOWN, norm_nombre
    low = norm_nombre(os.path.basename(path))
    for pat, code, _n, _c in KNOWN:
        if pat in low:
            for esp, _nom, alias in ESPERADOS:
                if code in alias:
                    return esp
            return code
    return None


def recibir(ws, uploads, comparar=False):
    """uploads: [(nombre, fileobj)]. Guarda cada archivo; si ya hay uno del mismo escenario
    (o el mismo Anexo / mismo nombre), el anterior se mueve a _retirados. -> resumen.
    Con comparar=True los archivos van a originales/_comparar/: no entran al libro ni reemplazan a nadie
    (p. ej. un Independiente anterior para compararlo con el actual)."""
    if comparar:
        return _recibir_comparar(ws, uploads)
    tmp_dir = os.path.join(ws.orig_dir, SUBIENDO)
    os.makedirs(tmp_dir, exist_ok=True)
    lote = _ts()
    actual = listar(ws)
    resumen, recibidos = [], []
    try:
        for nombre, fh in uploads:
            base = nombre_seguro(nombre)
            tmp = os.path.join(tmp_dir, base)
            with open(tmp, 'wb') as out:
                shutil.copyfileobj(fh, out, 1 << 20)
            cl = clasificar(tmp)
            if cl['tipo'] == 'ilegible':
                os.remove(tmp)
                raise ValueError(f'«{base}»: {cl["motivo"]}')
            recibidos.append((base, tmp, cl))
        # todos legibles: recién ahora se toca la carpeta
        for base, tmp, cl in recibidos:
            reemplaza = set()
            if os.path.exists(os.path.join(ws.orig_dir, base)):
                reemplaza.add(base)
            if cl['tipo'] == 'mdc':
                esc = _escenario_de(ws, base)
                if esc:
                    for e in actual['escenarios']:
                        if e['code'] == esc:
                            reemplaza.update(e['files'])
            elif cl['tipo'] == 'anexo':
                reemplaza.update(actual['anexos'])
            for f in sorted(reemplaza):
                if os.path.exists(os.path.join(ws.orig_dir, f)):
                    _retirar(ws, f, lote)
            os.replace(tmp, os.path.join(ws.orig_dir, base))
            resumen.append({'file': base, 'tipo': cl['tipo'], 'reemplaza': sorted(reemplaza),
                            'escenario': _escenario_de(ws, base) if cl['tipo'] == 'mdc' else None})
    finally:
        for _b, tmp, _c in recibidos:
            if os.path.exists(tmp):
                os.remove(tmp)
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return {'lote': lote, 'recibidos': resumen,
            'reindexar': any(r['tipo'] == 'mdc' or any(_es_mdc(ws, f) for f in r['reemplaza'])
                             for r in resumen)}


def _recibir_comparar(ws, uploads):
    cdir = os.path.join(ws.orig_dir, COMPARAR)
    os.makedirs(cdir, exist_ok=True)
    lote, resumen = _ts(), []
    for nombre, fh in uploads:
        base = nombre_seguro(nombre)
        tmp = os.path.join(cdir, SUBIENDO + base)
        with open(tmp, 'wb') as out:
            shutil.copyfileobj(fh, out, 1 << 20)
        cl = clasificar(tmp)
        if cl['tipo'] == 'ilegible':
            os.remove(tmp)
            raise ValueError(f'«{base}»: {cl["motivo"]}')
        dst = os.path.join(cdir, base)
        reemplaza = []
        if os.path.exists(dst):                       # mismo nombre en _comparar: el anterior a _retirados
            d = os.path.join(ws.orig_dir, RETIRADOS, lote)
            os.makedirs(d, exist_ok=True)
            shutil.move(dst, os.path.join(d, base))
            reemplaza.append(base)
        os.replace(tmp, dst)
        resumen.append({'file': base, 'tipo': cl['tipo'], 'reemplaza': reemplaza, 'escenario': None, 'comparar': True})
    return {'lote': lote, 'recibidos': resumen, 'reindexar': False}


def retirar_comparar(ws, file):
    base = nombre_seguro(file)
    src = os.path.join(ws.orig_dir, COMPARAR, base)
    if not os.path.exists(src):
        raise FileNotFoundError(base)
    lote = _ts()
    d = os.path.join(ws.orig_dir, RETIRADOS, lote)
    os.makedirs(d, exist_ok=True)
    shutil.move(src, os.path.join(d, base))
    return {'lote': lote, 'file': base, 'reindexar': False}


def _es_mdc(ws, file):
    return any(m['file'] == file for m in ws.mdcs)


def retirar(ws, file):
    base = nombre_seguro(file)
    if not os.path.exists(os.path.join(ws.orig_dir, base)):
        raise FileNotFoundError(base)
    era_mdc = _es_mdc(ws, base)
    lote = _ts()
    _retirar(ws, base, lote)
    return {'lote': lote, 'file': base, 'reindexar': era_mdc}
