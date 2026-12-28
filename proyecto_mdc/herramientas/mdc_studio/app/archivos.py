"""Gestión de los archivos del espacio de trabajo (workspace/originales).

El usuario decide desde la app qué xlsx sube: los 6 MdC, el Anexo 7 y otros libros de apoyo.
Los archivos viven solo en su equipo (workspace/originales, excluido de git). Al reemplazar o retirar uno, el
anterior se mueve a originales/_retirados/AAAAMMDD_hhmmss/. Solo se borran de verdad cuando el usuario lo pide
(«Eliminar» o «Vaciar retirados»), siempre dentro de originales/.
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


def _nombre_subido(nombre):
    """Nombre con que se guarda un archivo subido: validado y con tildes compuestas («o» + tilde suelta → «ó»,
    pasa con archivos que vienen de Mac o de un zip; así el nombre es más corto y uniforme)."""
    import unicodedata
    return nombre_seguro(unicodedata.normalize('NFC', nombre or ''))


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
    solo_copia = unicas(ws)
    if os.path.isdir(ret_dir):
        for lote in sorted(os.listdir(ret_dir), reverse=True)[:20]:
            dl = os.path.join(ret_dir, lote)
            if os.path.isdir(dl):
                for f in sorted(os.listdir(dl)):
                    fp = os.path.join(dl, f)
                    if os.path.isfile(fp):
                        retirados.append({'lote': lote, 'file': f, 'bytes': os.path.getsize(fp), 'unica': f'{lote}/{f}' in solo_copia})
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
            'anexos': anexos, 'retirados': retirados, 'retirados_total': _total_retirados(ws), 'comparar': comparar,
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


MAX_RUTA = 259          # Windows sin «rutas largas» activadas no abre ni guarda rutas más largas


def _revisar_largo(ws, base):
    """Error claro (en vez de «Internal Server Error») si la ruta más larga que tendrá el archivo no cabe en Windows:
    la de _retirados/<lote>/ cuando se reemplace."""
    if os.name != 'nt':
        return
    peor = os.path.join(os.path.abspath(ws.orig_dir), RETIRADOS, _ts(), base)
    if len(peor) > MAX_RUTA:
        raise ValueError(
            f'«{base}»: la carpeta de trabajo está muy adentro y la ruta del archivo llegaría a {len(peor)} caracteres '
            f'(Windows admite {MAX_RUTA + 1}). Copie la carpeta mdc_studio a una ruta corta (por ejemplo C:\\MdC) o '
            f'ábrala con «iniciar.bat --workspace C:\\MdC_ws», y vuelva a subir los archivos.')


def previa(ws, nombres):
    """Sin escribir nada: qué archivos del libro reemplazaría cada nombre si se sube al libro (mismo nombre o, por
    el nombre, mismo escenario). Sirve para ofrecer «solo para comparar» antes de que un MdC similar pise al actual.
    Es por nombre: un Anexo se reconoce recién al leerlo, así que aquí no aparece. -> [{file, escenario, reemplaza}]"""
    actual = listar(ws)
    en_libro = {a['file'] for a in actual['archivos']}
    out = []
    for n in nombres:
        base = _nombre_subido(n)
        rem = {base} if base in en_libro else set()
        esc = _escenario_de(ws, base)
        for e in actual['escenarios']:
            if esc and e['code'] == esc:
                rem.update(e['files'])
        out.append({'file': base, 'escenario': esc, 'reemplaza': sorted(rem)})
    return out


def recibir(ws, uploads, comparar=False, reemplaza_a=None):
    """uploads: [(nombre, fileobj)]. Guarda cada archivo; si ya hay uno del mismo escenario
    (o el mismo Anexo / mismo nombre), el anterior se mueve a _retirados. -> resumen.
    Con comparar=True los archivos van a originales/_comparar/: no entran al libro ni reemplazan a nadie
    (p. ej. un Independiente anterior para compararlo con el actual).
    reemplaza_a: archivo que el usuario eligió reemplazar («Reemplazar» en una ficha); pasa a _retirados en el mismo
    lote aunque el nuevo tenga otro nombre o escenario."""
    extra = nombre_seguro(reemplaza_a) if reemplaza_a else None
    if comparar:
        return _recibir_comparar(ws, uploads, extra)
    for nombre, _fh in uploads:                       # antes de escribir nada
        _revisar_largo(ws, _nombre_subido(nombre))
    tmp_dir = os.path.join(ws.orig_dir, SUBIENDO)
    os.makedirs(tmp_dir, exist_ok=True)
    lote = _ts()
    actual = listar(ws)
    resumen, recibidos = [], []
    try:
        for nombre, fh in uploads:
            base = _nombre_subido(nombre)
            tmp = os.path.join(tmp_dir, base)
            with open(tmp, 'wb') as out:
                shutil.copyfileobj(fh, out, 1 << 20)
            cl = clasificar(tmp)
            if cl['tipo'] == 'ilegible':
                os.remove(tmp)
                raise ValueError(f'«{base}»: {cl["motivo"]}')
            recibidos.append((base, tmp, cl))
        # todos legibles: recién ahora se toca la carpeta
        for i, (base, tmp, cl) in enumerate(recibidos):
            reemplaza = {extra} if extra and i == 0 and extra not in {b for b, _t, _c in recibidos} else set()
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


def _recibir_comparar(ws, uploads, extra=None):
    cdir = os.path.join(ws.orig_dir, COMPARAR)
    os.makedirs(cdir, exist_ok=True)
    lote, resumen = _ts(), []
    for nombre, _fh in uploads:
        _revisar_largo(ws, _nombre_subido(nombre))
    for nombre, fh in uploads:
        base = _nombre_subido(nombre)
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
    viejo = os.path.join(cdir, extra) if extra else None
    if viejo and resumen and os.path.exists(viejo) and extra not in {r['file'] for r in resumen}:
        d = os.path.join(ws.orig_dir, RETIRADOS, lote)
        os.makedirs(d, exist_ok=True)
        shutil.move(viejo, os.path.join(d, extra))
        resumen[0]['reemplaza'].append(extra)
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


# ------------------------------------------------------------------ eliminar de verdad (lo pide el usuario)
LOTE = re.compile(r'\d{8}_\d{6}(_\d+)?')


def _dentro(ws, p):
    """p (absoluta) si está dentro de originales/ (nunca fuera); si no, ValueError. Se comprueba con la ruta real,
    pero se devuelve la del camino de trabajo: la real puede ser larga (unión C:\\MdC_ws) y pasar el límite de 260."""
    base = os.path.realpath(ws.orig_dir)
    real = os.path.realpath(p)
    if not real.startswith(base + os.sep):
        raise ValueError('Ruta fuera de la carpeta del proyecto')
    return os.path.abspath(p)


CONFIRMAR = 'ELIMINAR'      # lo que hay que escribir para borrar algo que no tiene otra copia


def _clave(ws, nombre):
    """Escenario de un archivo por su nombre: código de MdC (IND, BLQ…), 'ANEXO' o None."""
    if 'anexo' in nombre.lower():
        return 'ANEXO'
    return _escenario_de(ws, nombre)


def unicas(ws):
    """'<lote>/<archivo>' de los retirados que son la única copia de un MdC o Anexo que ya no está en el proyecto
    (la más reciente de cada escenario sin archivo activo). Borrarlos sería perder ese MdC."""
    activos = {_clave(ws, f) for f in os.listdir(ws.orig_dir) if f.lower().endswith(EXTS) and not f.startswith('~$')}
    activos |= {m['code'] for m in ws.mdcs}
    for code, _n, alias in ESPERADOS:                       # IND_1 / IND_MG25 cuentan como IND
        if activos & set(alias):
            activos.add(code)
    ret_dir = os.path.join(ws.orig_dir, RETIRADOS)
    out, vistos = set(), set()
    if os.path.isdir(ret_dir):
        for lote in sorted(os.listdir(ret_dir), reverse=True):       # del más nuevo al más viejo
            dl = os.path.join(ret_dir, lote)
            if not os.path.isdir(dl):
                continue
            for f in sorted(os.listdir(dl)):
                k = _clave(ws, f)
                if k and k not in activos and k not in vistos:
                    vistos.add(k)
                    out.add(f'{lote}/{f}')
    return out


def eliminar(ws, file, donde='', confirmar=''):
    """Borra un archivo para siempre. donde: '' (originales/), 'comparar' (_comparar/) o 'retirado' (file =
    '<lote>/<archivo>' dentro de _retirados/). El lote que queda vacío también se borra.
    Un MdC o Anexo del proyecto, o el retirado que es su única copia, solo se borra con confirmar='ELIMINAR'."""
    if donde == 'retirado':
        lote, _, nombre = (file or '').replace('\\', '/').partition('/')
        if not LOTE.fullmatch(lote):
            raise ValueError(f'Lote no válido: «{lote}»')
        base = nombre_seguro(nombre)
        p = _dentro(ws, os.path.join(ws.orig_dir, RETIRADOS, lote, base))
    elif donde == 'comparar':
        base = nombre_seguro(file)
        p = _dentro(ws, os.path.join(ws.orig_dir, COMPARAR, base))
    elif donde == '':
        base = nombre_seguro(file)
        p = _dentro(ws, os.path.join(ws.orig_dir, base))
    else:
        raise ValueError(f'Lugar no válido: «{donde}»')
    if not os.path.isfile(p):
        raise FileNotFoundError(base)
    if confirmar != CONFIRMAR:
        if donde == '' and (_es_mdc(ws, base) or _clave(ws, base)):
            raise ValueError(f'«{base}» es un MdC o el Anexo del proyecto: para borrarlo para siempre escriba {CONFIRMAR} '
                             '(o use «Retirar», que se puede recuperar).')
        if donde == 'retirado' and f'{lote}/{base}' in unicas(ws):
            raise ValueError(f'«{base}» es la única copia que queda de ese MdC o Anexo: para borrarlo escriba {CONFIRMAR}.')
    era_mdc = donde == '' and _es_mdc(ws, base)
    bytes_ = os.path.getsize(p)
    os.remove(p)
    if donde == 'retirado':
        d = os.path.dirname(p)
        if not os.listdir(d):
            os.rmdir(d)
    return {'file': base, 'bytes': bytes_, 'reindexar': era_mdc}


def _total_retirados(ws):
    """{'archivos', 'bytes', 'lotes'} de todo originales/_retirados."""
    ret_dir = os.path.join(ws.orig_dir, RETIRADOS)
    n = b = k = 0
    if os.path.isdir(ret_dir):
        for lote in os.listdir(ret_dir):
            dl = os.path.join(ret_dir, lote)
            if os.path.isdir(dl):
                k += 1
                for f in os.listdir(dl):
                    fp = os.path.join(dl, f)
                    if os.path.isfile(fp):
                        n, b = n + 1, b + os.path.getsize(fp)
    return {'archivos': n, 'bytes': b, 'lotes': k}


def vaciar_retirados(ws):
    """Borra para siempre originales/_retirados (respaldos de archivos reemplazados, retirados y del Anexo), salvo la
    última copia de cada MdC o Anexo que ya no está en el proyecto (se borra aparte, con «Eliminar» y ELIMINAR)."""
    conservar = unicas(ws)
    ret_dir = os.path.join(ws.orig_dir, RETIRADOS)
    n = b = 0
    if os.path.isdir(ret_dir):
        _dentro(ws, ret_dir)
        for lote in os.listdir(ret_dir):
            dl = os.path.join(ret_dir, lote)
            if not os.path.isdir(dl):
                continue
            for f in os.listdir(dl):
                fp = os.path.join(dl, f)
                if f'{lote}/{f}' in conservar or not os.path.isfile(fp):
                    continue
                b += os.path.getsize(fp)
                os.remove(fp)
                n += 1
            if not os.listdir(dl):
                os.rmdir(dl)
        if not os.listdir(ret_dir):
            os.rmdir(ret_dir)
    return {'archivos': n, 'bytes': b, 'conservados': sorted(conservar)}
