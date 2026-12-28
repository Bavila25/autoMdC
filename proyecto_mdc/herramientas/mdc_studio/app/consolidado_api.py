"""Rutas del libro único (consolidado) y de la edición rápida. La unión está en consolidado.py y la vuelta en
consolidado_importar.py; aquí solo se conectan con el proyecto abierto, el registro, las versiones y el recálculo."""
import datetime
import glob
import os
import re
import shutil
import threading
import uuid

from fastapi import APIRouter, File, HTTPException, Request, UploadFile
from . import metricas
from .hilos import en_hilo
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse

from . import consolidado as C, consolidado_importar as I
from .xlsx_io import ruta_larga

router = APIRouter(prefix='/api/consolidado')
TAREA = C.Tarea()
PREVIA = {'p': None, 'raiz': None}                        # la última leída, sin aplicar
NOMBRE_OK = re.compile(r'[^\\/:*?"<>|]+\.xlsx', re.I)


def _srv():
    from . import server                                  # import tardío: server importa este módulo
    return server


def carpeta(w):
    return os.path.join(w.out_dir, 'consolidados')


def _ruta(w, archivo):
    """Un libro de la carpeta de consolidados (solo el nombre: no se aceptan rutas)."""
    archivo = str(archivo or '')
    p = os.path.join(carpeta(w), archivo)
    if not NOMBRE_OK.fullmatch(archivo) or not os.path.isfile(ruta_larga(p)):
        raise HTTPException(404, 'Ese consolidado ya no está en la carpeta de salida.')
    return p


def _local(req):
    s = _srv()
    return s.es_local(req.client.host if req.client else '') or not (s.ACC and s.ACC.red)


def libros(w):
    """Los consolidados exportados, el más nuevo primero. 'guardado': se guardó en Excel después de exportarlo."""
    out = []
    for p in glob.glob(os.path.join(glob.escape(carpeta(w)), '*.xlsx')):
        n = os.path.basename(p)
        if n.startswith('~$'):
            continue
        st = os.stat(p)
        m = re.search(r'(\d{8}_\d{6})', n)
        try:
            exp = datetime.datetime.strptime(m.group(1), '%Y%m%d_%H%M%S').timestamp() if m else None
        except ValueError:
            exp = None
        x = (w._load_json('consolidados.json', {}) or {}).get(n) or {}
        hecho = x.get('mtime')
        out.append({'archivo': n, 'fecha': datetime.datetime.fromtimestamp(exp or st.st_mtime).isoformat(timespec='seconds'),
                    'mb': round(st.st_size / 1048576, 1), 'guardado': abs(st.st_mtime - hecho) > 2 if hecho else True,
                    'guardado_en': datetime.datetime.fromtimestamp(st.st_mtime).isoformat(timespec='seconds'),
                    'importado': x.get('importado'), 'abierto': os.path.exists(os.path.join(carpeta(w), '~$' + n))})
    return sorted(out, key=lambda x: x['fecha'], reverse=True)


def _anotar(w, archivo, **datos):
    with w.lock:
        t = w._load_json('consolidados.json', {}) or {}
        t.setdefault(archivo, {}).update(datos)
        w._save_json('consolidados.json', {k: v for k, v in t.items() if os.path.exists(ruta_larga(os.path.join(carpeta(w), k)))})


def rapida(w):
    """Edición rápida = recálculo al editar apagado. Cuántas celdas y MdC esperan el recálculo."""
    pend = w.codigos_pendientes() if w.ready else []
    n = 0
    for c in pend:
        v = next((x for x in reversed(w.versions) if c in (x.get('recalc') or {})), None)
        ya = set(v['entries']) if v else set()
        n += sum(1 for (k, _, _), (_, eid) in w.overlay.items() if k == c and eid not in ya)
    return {'activa': not _srv().AUTO.activo(w), 'puede': w.puede_recalcular(), 'mdc': [C.NOMBRE.get(c, c) for c in pend], 'celdas': n,
            'recalculando': w.recalc_job.running}


@router.get('')
def estado(req: Request):
    w = _srv().ws()
    t = {k: v for k, v in TAREA.estado().items() if k != 'resultado' or TAREA.e['que'] == 'exportar'}
    p = PREVIA['p'] if PREVIA['raiz'] == w.root else None
    return {'falta': C.faltantes(w), 'tarea': t, 'libros': libros(w), 'local': _local(req), 'carpeta': carpeta(w),
            'previa': p['id'] if p else None, 'rapida': rapida(w), 'ronda': C.ronda_de(w)['nombre']}


@router.get('/rapida')
def rapida_estado():
    return rapida(_srv().ws())


def _ocupado(w):
    if _srv().PAQ.ocupado():
        raise HTTPException(409, 'Hay un paquete de cambios en curso; espere a que termine.')


def _iniciar(que, fn):
    try:
        return TAREA.iniciar(que, fn)
    except RuntimeError as e:
        raise HTTPException(409, str(e))


@router.post('/exportar')
async def exportar(req: Request):
    """Arma el libro único en segundo plano. Body: {abrir: abrirlo en Excel al terminar (solo en este equipo)}"""
    s = _srv()
    b, w, abrir = await s._body(req), s.need_ready(), _local(req)
    _ocupado(w)
    falta = C.faltantes(w)
    if falta:
        raise HTTPException(400, f'Para el libro único hacen falta los seis MdC. Falta: {", ".join(falta)}.')

    def correr(avance, cancelado):
        r = C.exportar(w, carpeta(w), None, avance, cancelado)
        _anotar(w, r['archivo'], mtime=os.path.getmtime(ruta_larga(r['ruta'])))
        if b.get('abrir') and abrir:
            avance(99, 'Abriendo en Excel (la primera vez tarda 1-2 min)…')
            try:
                r['abierto'] = s.abrir_en_excel(r['ruta'])
            except (OSError, RuntimeError) as e:
                r['avisos'].append(f'No se pudo abrir en Excel: {e}')
        return r
    return _iniciar('exportar', correr)


@router.get('/tarea')
def tarea():
    return TAREA.estado() if TAREA.e['que'] == 'exportar' else {**TAREA.estado(), 'resultado': None}


@router.post('/cancelar')
def cancelar():
    return {'ok': TAREA.cancelar()}


@router.get('/archivo')
def archivo(archivo: str):
    p = _ruta(_srv().ws(), archivo)
    return FileResponse(ruta_larga(p), filename=archivo, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@router.post('/abrir')
@en_hilo
async def abrir(req: Request):
    s = _srv()
    b = await s._body(req)
    if not _local(req):
        raise HTTPException(403, 'Desde otro equipo, use «Descargar».')
    try:
        return {'msg': s.abrir_en_excel(_ruta(s.ws(), b.get('archivo')))}
    except (OSError, RuntimeError) as e:
        raise HTTPException(400, str(e))


# ---------------------------------------------------------------------- importar
def _leer(w, copia, nombre, origen=None):
    """copia: archivo temporal propio (se borra al terminar)."""
    PREVIA.update(p=None, raiz=None)

    def correr(avance, cancelado):
        try:
            p = I.previa(w, copia, nombre, avance, cancelado)
            p['origen'] = origen
            PREVIA.update(p=p, raiz=w.root)
            return {'id': p['id']}
        finally:
            try:
                os.remove(copia)
            except OSError:
                pass
    return _iniciar('importar', correr)


def _temporal(w):
    d = os.path.join(w.root, '.cache')
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, f'importar_{uuid.uuid4().hex[:8]}.xlsx')


@router.post('/leer')
async def leer(req: Request):
    """Lee un consolidado de la carpeta de salida (lo último guardado en Excel). Se trabaja sobre una copia."""
    s = _srv()
    b, w = await s._body(req), s.need_ready()
    if TAREA.e['running']:
        raise HTTPException(409, 'Ya hay un consolidado en curso; espere a que termine.')
    p, t = _ruta(w, b.get('archivo')), _temporal(w)
    try:
        await run_in_threadpool(shutil.copyfile, ruta_larga(p), t)
    except OSError:
        raise HTTPException(423, 'Excel está usando el archivo. Guárdelo, espere a que termine de guardar y vuelva a intentarlo.')
    return _leer(w, t, os.path.basename(p), os.path.basename(p))


@router.post('/subir')
async def subir(file: UploadFile = File(...)):
    w = _srv().need_ready()
    if TAREA.e['running']:
        raise HTTPException(409, 'Ya hay un consolidado en curso; espere a que termine.')
    nombre = os.path.basename((file.filename or '').replace('\\', '/'))
    if not nombre.lower().endswith('.xlsx'):
        raise HTTPException(400, 'Suba el consolidado guardado como .xlsx.')
    t = _temporal(w)

    def copiar():
        with open(t, 'wb') as dst:
            shutil.copyfileobj(file.file, dst, 1 << 20)
    await run_in_threadpool(copiar)
    return _leer(w, t, nombre)


def _previa(w, pid=None):
    p = PREVIA['p']
    if not p or PREVIA['raiz'] != w.root or (pid and p['id'] != pid):
        raise HTTPException(404, 'Esa vista previa ya no está. Vuelva a importar el archivo.')
    return p


@router.get('/previa')
def previa():
    return I.resumen(_previa(_srv().ws()))


@router.post('/descartar')
def descartar():
    PREVIA.update(p=None, raiz=None)
    return {'ok': True}


@router.post('/aplicar')
async def aplicar(req: Request):
    """Body: {id, forzar: [n.º de conflicto], recalcular}. Al registro, versión nueva y (si se pide) un solo recálculo."""
    s = _srv()
    b, w = await s._body(req), s.need_ready()
    _ocupado(w)
    p = _previa(w, b.get('id'))
    try:
        e = await run_in_threadpool(I.aplicar, w, p, b.get('forzar'))
    except ValueError as x:
        raise HTTPException(400, str(x))
    if e is None:
        raise HTTPException(400, 'La app ya tenía todos esos cambios.')
    PREVIA.update(p=None, raiz=None)
    if p.get('origen'):
        _anotar(w, p['origen'], importado=e['ts'])
    recalcular = bool(b.get('recalcular')) and w.puede_recalcular()
    codes = sorted({c['code'] for c in e['cells']})
    await run_in_threadpool(_version, w, e['label'], recalcular)
    return {'ok': True, 'entrada': {'id': e['id'], 'label': e['label'], 'n': len(e['cells'])}, 'mdc': [C.NOMBRE[c] for c in codes],
            'recalculando': recalcular}


def _version(w, nota, recalcular):
    """Con recálculo: versión + recálculo de los MdC con cambios, en segundo plano. Sin él: solo la versión."""
    if not recalcular:
        w.save_version(nota)
        return
    s = _srv()
    if s.AUTO.timer:                                      # que no se duplique con el automático
        s.AUTO.timer.cancel()
        s.AUTO.cuando = None
    threading.Thread(target=metricas.tarea('Libro único: recalcular', _recalcular), args=(w, nota), daemon=True).start()


def _recalcular(w, nota):
    from .descargas import Descargas
    s = _srv()
    Descargas._esperar_recalculo(w)
    try:
        w.clasificar_inertes()
        pend = w.codigos_pendientes()
        if pend:
            w.recalc_parcial(nota)
            if not w.recalc_job.error and not w.recalc_job.cancelar:
                s.anexo_auto(w, pend)
        else:
            w.save_version(nota)                          # p. ej. solo comentarios o etiquetas
    except Exception as e:  # noqa: BLE001 (se ve en el indicador de recálculo)
        w.recalc_job.error = str(e)


@router.post('/recalcular')
def recalcular():
    """Un recálculo ahora, sin salir de la edición rápida."""
    w = _srv().need_ready()
    _ocupado(w)
    if not w.puede_recalcular():
        raise HTTPException(400, 'Este equipo no tiene Excel ni LibreOffice para recalcular.')
    if w.recalc_job.running:
        raise HTTPException(409, 'Ya hay un recálculo en curso.')
    if not w.codigos_pendientes():
        return {'ok': True, 'nada': True}
    _version(w, 'Recálculo automático', True)
    return {'ok': True}
