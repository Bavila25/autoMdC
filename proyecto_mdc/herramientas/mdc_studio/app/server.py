import os
import shutil
import threading
import time as _time
import webbrowser
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, RedirectResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles

from . import archivos
from . import metricas
from .hilos import en_hilo as _en_hilo
from . import estructura as ESTR
from .acceso import COOKIE, DURACION, USUARIO, Acceso, anfitrion, es_local
from .libro import Libro
from .proyecto import Proyecto
from . import comparar as CMP
from . import procesos
from .visor import Visor, abrir_en_excel
from .dependencias import Grafo
from .anexo_vivo import AnexoVivo
from .catalogo_proyectos import CatalogoProyectos
from .model import Workspace, parse_input
from .sim import Simulador
from .escenario import Escenarios
from .consolidado_api import router as consolidado_router
from .paquete import PAQ, router as paquete_router
from .rondas import router as rondas_router
from .traer import para_ambito, router as traer_router
from .vinculos import NUM as VINCULO

HERE = os.path.dirname(os.path.abspath(__file__))
app = FastAPI(title='MdC Studio')
procesos.ajustar_gc()                       # menos pasadas del recolector (grafos de millones de objetos)


@app.on_event('shutdown')
def _cerrar_procesos():
    procesos.cerrar()                       # al cerrar la app no espera lecturas a medio camino


app.include_router(paquete_router)          # Cambios automáticos (componente aparte: app/paquete.py)
app.include_router(traer_router)            # Traer fórmulas de otro MdC (app/traer.py)
app.include_router(rondas_router)           # Comparativa entre dos rondas de MdC (app/rondas.py)
app.include_router(consolidado_router)      # Los seis MdC en un solo libro, ida y vuelta (app/consolidado*.py)
WS: Workspace = None
SIM: Simulador = None
ESC = Escenarios()
LIB: Libro = None
VIS: Visor = None
DEP: Grafo = None
CATALOGO: CatalogoProyectos = None
_proyecto_lock = threading.RLock()


class AutoRecalc:
    """Tras editar, recalcula en segundo plano solo los MdC con cambios (espera unos segundos por si siguen
    editando). Se puede desactivar; requiere LibreOffice."""
    ESPERA = 6

    REINICIAR_HASTA = 50     # % de avance hasta el que conviene cancelar y recalcular todo junto

    def __init__(self):
        self.timer = None
        self.cuando = None       # hora (time.time) del próximo recálculo programado
        self.lock = threading.Lock()

    def faltan(self):
        import time
        return max(0, round(self.cuando - time.time())) if self.cuando else None

    def activo(self, w):
        return w.puede_recalcular() and (w._load_json('config_app.json', {}) or {}).get('auto_recalc', True)

    def programar(self, segundos=None):
        w = WS
        if w is None or not self.activo(w):
            return
        with self.lock:
            if self.timer:
                self.timer.cancel()
            import time
            self.cuando = time.time() + (segundos or self.ESPERA)
            self.timer = threading.Timer(segundos or self.ESPERA, self._correr, args=(w,))
            self.timer.daemon = True
            self.timer.start()

    def detener(self):
        with self.lock:
            if self.timer:
                self.timer.cancel()
            self.timer = self.cuando = None

    def _correr(self, w):
        import time
        self.cuando = None
        if w is not WS or not self.activo(w):             # se cambió de proyecto o se pasó a edición rápida
            return
        j = w.recalc_job
        if j.running and getattr(j, 'firma', None) is not None and w._firma() != j.firma \
                and j.motor == 'LibreOffice' and j.progreso()[0] < self.REINICIAR_HASTA:
            w.cancelar_recalc()                           # hubo más ediciones al poco de empezar: todo junto
            for _ in range(40):
                if not j.running:
                    break
                time.sleep(.25)
        if w.index_job.running or j.running or (LIB is not None and LIB.job['running']) or PAQ.ocupado():
            self.programar(8)
            return
        w.clasificar_inertes()                            # comentarios, etiquetas…: no piden recálculo
        pend = w.codigos_pendientes()
        if not pend:
            return
        try:
            w.recalc_parcial()
        except Exception as e:  # el error se ve en el indicador de recálculo
            w.recalc_job.error = str(e)
            return
        anexo_auto(w, pend)


def _precargar_grafos(w):
    """Tras indexar, carga en memoria los grafos de dependencias (así marcar «lo ligado» al editar no congela)."""
    import time
    while w is WS and (not w.ready or w._grafos_armando):   # los arma el indexado en procesos aparte
        time.sleep(2)
    for code in list(w.codes):
        if w is not WS:
            return
        try:
            w.grafo().grafo(code)
        except Exception:                                  # noqa: BLE001 (informativo)
            pass
    try:
        w.clasificar_inertes()                             # ediciones ya registradas que no piden recálculo
    except Exception:                                      # noqa: BLE001
        pass
    try:                                                   # lo que ya traen los originales, para el control de salida
        from .control import Control
        c = Control(w)
        for code in list(w.codes):
            if w is WS:
                c._original(code)
    except Exception:                                      # noqa: BLE001
        pass
    if w is WS:
        procesos.congelar()                               # los grafos viven toda la sesión: el gc deja de recorrerlos


ANEXO_SEGUIR = set()      # MdC con fórmulas editadas con «Editar en: Anexo»: su bloque pasa al Anexo al recalcular


def anexo_auto(w, codes):
    """Si está activo «Anexo al día», actualiza en el Anexo del proyecto los bloques de esos MdC (y siempre los de
    MdC editados con «Editar en: Anexo» con fórmulas, que solo pueden pasar con su valor ya recalculado)."""
    try:
        av = AnexoVivo(w)
        seguir = sorted(set(codes) & ANEXO_SEGUIR)
        ANEXO_SEGUIR.difference_update(seguir)
        if av.auto() or seguir:
            r = av.actualizar(codes if av.auto() else seguir)
            if r.get('hechos'):
                w._save_json('anexo_ultimo.json', {**r, 'fecha': __import__('app.model', fromlist=['now_iso']).now_iso()})
    except Exception as e:  # informativo: no corta la edición
        w._save_json('anexo_ultimo.json', {'error': str(e)})


AUTO = AutoRecalc()


def abrir_workspace(pid):
    """Abre el proyecto pid: crea su Workspace, Simulador y Libro y los deja como globales.
    No cambia si el proyecto actual está leyendo, recalculando o corriendo una tarea del libro."""
    global WS, SIM, LIB, VIS, DEP
    with _proyecto_lock:
        carpeta = CATALOGO.carpeta(pid)
        if WS is not None and (WS.index_job.running or WS.recalc_job.running or (LIB is not None and LIB.job['running'])):
            raise ValueError('El proyecto actual está leyendo, recalculando o corriendo una tarea: espere a que termine.')
        if WS is not None:
            procesos.descongelar()                         # lo del proyecto anterior vuelve a poder liberarse
        w = Workspace(str(carpeta))
        WS, SIM, LIB, VIS, DEP = w, Simulador(w), Libro(w), Visor(w), w.grafo()
        threading.Thread(target=metricas.tarea('Abrir proyecto: precargar grafos', _precargar_grafos), args=(w,), daemon=True).start()
        CATALOGO.seleccionar(pid)
        w.start_index()
        return w


def ws():
    if WS is None:
        raise HTTPException(503, 'Espacio de trabajo no inicializado')
    return WS


def need_ready():
    w = ws()
    if not w.ready:
        raise HTTPException(409, 'Indexando los MdC, espere un momento…')
    return w


@app.get('/')
def index():
    """La página con cada js/css marcado con su fecha (?v=…): al actualizar la app, el navegador baja lo nuevo."""
    import re
    with open(os.path.join(HERE, 'static', 'index.html'), encoding='utf-8') as fh:
        html = fh.read()

    def marca(m):
        p = os.path.join(HERE, 'static', m.group(2))
        v = int(os.path.getmtime(p)) if os.path.exists(p) else 0
        return f'{m.group(1)}/static/{m.group(2)}?v={v}"'
    html = re.sub(r'((?:src|href)=")/static/([\w.-]+\.(?:js|css))"', marca, html)
    return Response(html, media_type='text/html; charset=utf-8', headers={'Cache-Control': 'no-cache'})


# ------------------------------------------------------------------ tiempos de uso (app/metricas.py)
@app.middleware('http')
async def _medir(request, call_next):
    """Cuánto tarda cada pedido. Va antes que _acceso en el archivo, así corre por dentro y ya sabe quién pide."""
    metodo, path = request.method, request.url.path
    if metricas.ruido(metodo, path):
        return await call_next(request)
    t0, ok = _time.perf_counter(), False
    try:
        r = await call_next(request)
        ok = r.status_code < 500                          # 4xx (p. ej. «espere, hay un recálculo») no es lentitud
        return r
    finally:
        ruta = getattr(request.scope.get('route'), 'path', None)   # la plantilla, sin ids ni parámetros
        if ruta and not metricas.ruido(metodo, ruta):     # una ruta que no existe no se anota (texto libre)
            metricas.anotar(metricas.accion_de_pedido(metodo, ruta), _time.perf_counter() - t0, USUARIO.get(), ok)


# ------------------------------------------------------------------ acceso en red (modo equipo)
ACC: Acceso = None
PUBLICAS = {'/login', '/api/login', '/favicon.ico'}


@app.middleware('http')
async def _acceso(request, call_next):
    """En modo red: desde este PC se entra sin login (anfitrión); desde otro equipo hace falta sesión."""
    if ACC is None:
        return await call_next(request)
    ip = request.client.host if request.client else ''
    path = request.url.path
    if es_local(ip):
        nombre = anfitrion() + ' (anfitrión)'
    elif not ACC.red:
        return JSONResponse({'detail': 'Solo desde este equipo.'}, status_code=403)
    else:
        nombre = ACC.leer_sesion(request.cookies.get(COOKIE, ''))
        if not nombre and path not in PUBLICAS:
            if path.startswith('/api/'):
                return JSONResponse({'detail': 'Inicie sesión para usar MdC Studio en red.'}, status_code=401)
            return RedirectResponse('/login', status_code=303)
    tok = USUARIO.set(nombre)
    try:
        if nombre:
            ACC.visto(nombre, ip)
        return await call_next(request)
    finally:
        USUARIO.reset(tok)


def _anfitrion_o_403(request):
    if request is not None and ACC is not None and ACC.red and not es_local(request.client.host if request.client else ''):
        raise HTTPException(403, 'Solo quien tiene la app abierta en su PC (el anfitrión) puede hacer esto.')


_LOGIN = '''<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>MdC Studio · Entrar</title><style>
:root{color-scheme:light dark}body{margin:0;min-height:100vh;display:grid;place-items:center;background:#0f172a;
font-family:"Segoe UI",system-ui,sans-serif;color:#e2e8f0}form{background:#1e293b;padding:28px 26px;border-radius:10px;
width:min(340px,calc(100vw - 32px));box-sizing:border-box;display:flex;flex-direction:column;gap:12px}
h1{margin:0 0 4px;font-size:19px}p{margin:0;color:#94a3b8;font-size:13px}label{font-size:13px;display:flex;flex-direction:column;gap:4px}
input{font:inherit;padding:9px 10px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#e2e8f0}
button{font:inherit;padding:10px;border:0;border-radius:6px;background:#2563eb;color:#fff;font-weight:600;cursor:pointer}
#err{color:#fca5a5;font-size:13px;min-height:1em}</style></head><body>
<form id="f"><h1>▦ MdC Studio</h1><p>Entre con el usuario que le dio quien tiene la app abierta.</p>
<label>Usuario<input name="usuario" autocomplete="username" required autofocus></label>
<label>Contraseña<input name="clave" type="password" autocomplete="current-password" required></label>
<div id="err"></div><button>Entrar</button></form>
<script>document.getElementById('f').onsubmit=async e=>{e.preventDefault();const d=Object.fromEntries(new FormData(e.target));
const r=await fetch('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(d)});
if(r.ok)location.href='/';else document.getElementById('err').textContent=(await r.json()).detail||'No se pudo entrar.'};</script>
</body></html>'''


@app.get('/login')
def login_pagina():
    return Response(_LOGIN, media_type='text/html; charset=utf-8', headers={'Cache-Control': 'no-store'})


@app.post('/api/login')
@_en_hilo
async def login(req: Request):
    b = await _body(req)
    ip = req.client.host if req.client else ''
    try:
        ok = ACC is not None and ACC.verificar(b.get('usuario'), b.get('clave'), ip)
    except PermissionError as e:
        raise HTTPException(429, str(e))
    if not ok:
        raise HTTPException(401, 'Usuario o contraseña incorrectos.')
    r = JSONResponse({'ok': True})
    r.set_cookie(COOKIE, ACC.emitir(b['usuario'].strip()), max_age=DURACION, httponly=True, samesite='strict')
    return r


@app.post('/api/logout')
def logout():
    r = JSONResponse({'ok': True})
    r.delete_cookie(COOKIE)
    return r


@app.get('/api/metricas')
def metricas_resumen(req: Request, dias: int = 7):
    """Tiempos de uso de los últimos días (solo el anfitrión: muestra quién hizo qué y cuánto tardó)."""
    _anfitrion_o_403(req)
    return metricas.resumen(max(1, min(dias, metricas.DIAS_GUARDADOS)))


@app.get('/api/usuarios')
def usuarios(req: Request):
    local = es_local(req.client.host if req.client else '')
    return {'red': bool(ACC and ACC.red), 'yo': USUARIO.get(), 'anfitrion': local,
            'usuarios': ACC.usuarios() if ACC and local else [], 'conectados': ACC.conectados() if ACC else []}


@app.post('/api/usuarios')
@_en_hilo
async def usuarios_guardar(req: Request):
    _anfitrion_o_403(req)
    b = await _body(req)
    try:
        return {'ok': True, 'usuario': ACC.guardar_usuario(b.get('nombre'), b.get('clave'))}
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.delete('/api/usuarios/{nombre}')
def usuarios_borrar(nombre: str, req: Request):
    _anfitrion_o_403(req)
    try:
        ACC.borrar_usuario(nombre)
    except ValueError as e:
        raise HTTPException(400, str(e))
    return {'ok': True}


@app.middleware('http')
async def _sin_cache_vieja(request, call_next):
    r = await call_next(request)
    if request.url.path.startswith('/static/'):
        r.headers['Cache-Control'] = 'no-cache'           # el navegador pregunta si cambió (304 si no)
    return r


app.mount('/static', StaticFiles(directory=os.path.join(HERE, 'static')), name='static')


_TIPO_LIBRO = {}          # (ruta, fecha) -> tipo: no abrir los libros en cada consulta de estado


def _anexo_de(w):
    """Nombre del Anexo 7 del proyecto (el mismo que usa el Anexo vivo) o None."""
    for o in sorted(w.others, key=lambda x: x['file']):
        p = os.path.join(w.orig_dir, o['file'])
        try:
            k = (p, os.path.getmtime(p))
        except OSError:
            continue
        if k not in _TIPO_LIBRO:
            _TIPO_LIBRO[k] = archivos.clasificar(p)['tipo']
        if _TIPO_LIBRO[k] == 'anexo':
            return o['file']
    return None


@app.get('/api/estado')
def estado():
    w = ws()
    sheets = []
    if w.ready:
        for s, meta in w.meta.items():
            n_diff = len(w.unified(s)['diff']) if s in w._edited_sheets else len(w.base_diff.get(s, ()))
            sheets.append({'sheet': s, 'n_diff': n_diff, 'n_edit': len(w._edited_sheets.get(s, ())),
                           'state': meta['state'], 'present': meta['present']})
    return {'mdcs': [{k: m[k] for k in ('code', 'name', 'color', 'file')} for m in w.mdcs],
            'otros': w.others, 'ready': w.ready, 'indexado': w.index_job.as_dict(),
            'recalculo': w.recalc_job.as_dict(), 'hojas': sheets, 'auto_en': AUTO.faltan(),
            'yo': USUARIO.get(), 'red': bool(ACC and ACC.red), 'conectados': ACC.conectados() if ACC else [],
            'ultimo': ({k: w.journal[-1].get(k) for k in ('id', 'usuario', 'label', 'ts')} | {'n': len(w.journal[-1]['cells'])}
                       if w.journal else None),
            'cambios': len(w.journal), 'versiones': w.versions[-10:],
            'pendientes': w.pending_by_code() if w.ready else {},
            'libreoffice': w.puede_recalcular(), 'recalculador': w.recalculador(), 'workspace': w.root,
            'anexo': _anexo_de(w), 'hojas_anexo': {c: list(v[1:]) for c, v in GA_MDC().items()},
            'disco_libre': _disco_libre(w.root)}


def _disco_libre(ruta):
    """Bytes libres en el disco del proyecto (None si no se puede saber)."""
    try:
        return shutil.disk_usage(ruta).free
    except OSError:
        return None


def GA_MDC():
    """Bloque del Anexo de cada MdC: {código: (ruta, hoja, fila inicial, fila final)}."""
    from .anexo_vivo import GA
    return GA.MDC


# ------------------------------------------------------------------ descargar los archivos con las ediciones
@app.get('/api/descargas')
def descargas_lista():
    """Archivos que se pueden descargar: cada MdC con sus ediciones del registro y el Anexo del proyecto."""
    w = need_ready()
    pend = set(w.codigos_pendientes())
    items = [{'id': 'mdc:' + m['code'], 'tipo': 'mdc', 'code': m['code'], 'file': m['file'],
              'cambios': sum(len(v) for v in w.ediciones(m['code']).values()),
              'por_recalcular': m['code'] in pend} for m in w.mdcs]
    an = _anexo_de(w)
    if an:
        hist = w._load_json('anexo_historial.json', []) or []
        sin_escribir = sum(len(c) for c in Visor(w)._ediciones().get(an, {}).values())
        items.append({'id': 'anexo', 'tipo': 'anexo', 'file': an, 'cambios': sum(h.get('celdas', 0) for h in hist) + sin_escribir,
                      'modificado': __import__('datetime').datetime.fromtimestamp(
                          os.path.getmtime(os.path.join(w.orig_dir, an))).isoformat(timespec='minutes')})
    return {'items': items, 'motor': w.recalculador(), 'excel': w.recalculador() == 'Excel' or w.excel_disponible(),
            'preparando': _desc().estado()}


DESC = None


def _desc():
    global DESC
    if DESC is None:
        from .descargas import Descargas
        DESC = Descargas()
    return DESC


@app.post('/api/descargar/preparar')
@_en_hilo
async def descargar_preparar(req: Request):
    """Arma en segundo plano los archivos elegidos (ids: mdc:IND…, anexo), recalculados con Excel."""
    b = await _body(req)
    w = need_ready()
    if PAQ.ocupado():
        raise HTTPException(409, 'Hay un paquete de cambios en curso; descargue cuando termine.')
    if AUTO.timer:                                         # el recálculo lo hace la descarga: no duplicar
        AUTO.timer.cancel()
        AUTO.cuando = None
    try:
        _desc().iniciar(w, b.get('ids') or [], _anexo_de(w), anexo_auto, b.get('nombres') or {}, b.get('zip'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    except RuntimeError as e:
        raise HTTPException(409, str(e))
    return _desc().estado()


@app.get('/api/control')
def control_salida(mdcs: str = '', anexo: int = 1):
    """Control de salida (solo lee): errores nuevos, fórmulas que pasaron a valor, vínculos, totales y Anexo."""
    w = need_ready()
    from . import control as CTL
    return CTL.controlar(w, [c for c in mdcs.split(',') if c] or None, bool(anexo))


@app.post('/api/control/corregir')
@_en_hilo
async def control_corregir(req: Request):
    """Una corrección pedida desde el control de salida (queda en el Registro): reponer fórmulas, marcar «a propósito»,
    apuntar vínculos al proyecto, deshacer las ediciones que causaron un error o descuadre, actualizar el Anexo."""
    b = await _body(req)
    w = need_ready()
    from . import control as CTL
    if b.get('accion') == 'anexo':
        _sin_trabajos(w)
    try:
        return CTL.corregir(w, b.get('accion'), b.get('code'), b.get('tipo'))
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.get('/api/control/reporte')
def control_reporte(mdcs: str = '', anexo: int = 1):
    """El control de ahora en un libro aparte (Resumen, Hallazgos, Celdas). Quedan los 10 últimos en salida/_controles."""
    w = need_ready()
    from . import control as CTL
    r = CTL.controlar(w, [c for c in mdcs.split(',') if c] or None, bool(anexo), completo=True)
    d = os.path.join(w.out_dir, '_controles')
    os.makedirs(d, exist_ok=True)
    for viejo in sorted(os.listdir(d))[:-9]:
        try:
            os.remove(os.path.join(d, viejo))
        except OSError:
            pass
    nombre = 'Control_de_salida_' + r['fecha'].replace('-', '').replace(':', '').replace('T', '_') + '.xlsx'
    p = CTL.reporte_xlsx(r, os.path.join(d, nombre))
    return FileResponse(p, filename=nombre,
                        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.get('/api/descargar/estado')
def descargar_estado():
    return _desc().estado()


@app.get('/api/descargar/archivo')
def descargar_archivo(lote: str, reporte: int = 0):
    p = _desc().ruta(lote, 'reporte' if reporte else 'ruta')
    if not p:
        raise HTTPException(404, 'La descarga no está lista o ya no está disponible.')
    return FileResponse(p, filename=os.path.basename(p),
                        media_type='application/zip' if p.endswith('.zip') else None)


# ------------------------------------------------------------------ archivos del espacio de trabajo
def _sin_trabajos(w):
    if w.index_job.running or w.recalc_job.running or (LIB is not None and LIB.job['running']):
        raise HTTPException(409, 'Hay un indexado o recálculo en curso; espere a que termine.')


@app.post('/api/dependencias')
@_en_hilo
async def dependencias(req: Request):
    """Qué celdas dependen (por fórmulas) de las celdas dadas en un MdC."""
    b = await _body(req)
    w = need_ready()
    celdas = [c for c in (b.get('celdas') or []) if __import__('re').fullmatch(r'[A-Za-z]{1,3}\d+', c)][:200]
    if not celdas or b.get('code') not in w.codes:
        raise HTTPException(400, 'Faltan MdC o celdas.')
    r = DEP.dependientes(b['code'], b.get('sheet'), celdas)
    if not b.get('todas_las_hojas'):
        r['en_hoja'] = {k: v for k, v in r['en_hoja'].items() if k == b.get('hoja_vista', b.get('sheet'))}
    return r


@app.get('/api/impacto')
def impacto():
    """Qué cambió de verdad en el último recálculo automático."""
    v = ws().latest_recalc()
    if not v or not v.get('impacto'):
        return {'version': v['id'] if v else None, 'impacto': {}}
    return {'version': v['id'], 'ts': v.get('recalc_ts'), 'impacto': v['impacto']}


@app.get('/api/anexo-vivo')
def anexo_vivo_estado():
    w = need_ready()
    try:
        e = AnexoVivo(w).estado()
    except ValueError as err:
        raise HTTPException(400, str(err))
    return {**e, 'auto': AnexoVivo(w).auto(), 'ultimo': w._load_json('anexo_ultimo.json', None),
            'recalculador': w.recalculador()}


@app.post('/api/anexo-vivo/actualizar')
@_en_hilo
async def anexo_vivo_actualizar(req: Request):
    b = await _body(req)
    w = need_ready()
    _sin_trabajos(w)
    try:
        return AnexoVivo(w).actualizar(b.get('codes') or None)
    except ValueError as err:
        raise HTTPException(400, str(err))


@app.post('/api/anexo-vivo/liberar')
@_en_hilo
async def anexo_vivo_liberar(req: Request):
    b = await _body(req)
    try:
        return AnexoVivo(need_ready()).liberar(b.get('code'))
    except (ValueError, KeyError) as err:
        raise HTTPException(400, str(err))


@app.post('/api/anexo-vivo/auto')
@_en_hilo
async def anexo_vivo_auto(req: Request):
    w = ws()
    b = await _body(req)
    cfg = w._load_json('config_app.json', {}) or {}
    cfg['anexo_auto'] = bool(b.get('activo'))
    w._save_json('config_app.json', cfg)
    return {'auto': cfg['anexo_auto']}


@app.get('/api/auto-recalc')
def auto_recalc_estado():
    w = ws()
    return {'activo': AUTO.activo(w), 'libreoffice': w.puede_recalcular(), 'recalculador': w.recalculador(), 'pendientes': w.codigos_pendientes() if w.ready else []}


@app.post('/api/recalcular/cancelar')
def recalcular_cancelar():
    return {'ok': ws().cancelar_recalc()}


@app.post('/api/registro/rehacer')
@_en_hilo
async def rehacer(req: Request):
    """Ctrl+Y: vuelve a aplicar una entrada deshecha (la misma, con su id)."""
    w = need_ready()
    b = await _body(req)
    try:
        e = w.rehacer(b.get('entrada') or {})
    except ValueError as err:
        raise HTTPException(400, str(err))
    AUTO.programar()
    return {'ok': True, 'entrada': e, 'anexo': _anexo_deshacer(w, e['id'], rehacer=True)}


@app.post('/api/auto-recalc')
@_en_hilo
async def auto_recalc_cambiar(req: Request):
    w = ws()
    b = await _body(req)
    cfg = w._load_json('config_app.json', {}) or {}
    cfg['auto_recalc'] = bool(b.get('activo'))
    w._save_json('config_app.json', cfg)
    if cfg['auto_recalc']:
        AUTO.programar(1)
    else:
        AUTO.detener()                                    # edición rápida: tampoco el que ya estaba programado
    return {'activo': AUTO.activo(w)}


@app.get('/api/archivos')
def archivos_listar():
    return archivos.listar(ws())


@app.post('/api/archivos/subir')
def archivos_subir(files: list[UploadFile] = File(...), comparar: str = Form(''), reemplaza: str = Form('')):
    """Sube uno o varios xlsx/xlsm a originales/. El anterior del mismo escenario va a _retirados/.
    Con comparar=1 van a originales/_comparar/ (no entran al libro ni reemplazan a nadie).
    reemplaza=<archivo>: ese archivo también pasa a _retirados («Reemplazar» en una ficha)."""
    w = ws()
    _sin_trabajos(w)
    try:
        r = archivos.recibir(w, [(f.filename, f.file) for f in files], comparar=comparar in ('1', 'true', 'si'),
                             reemplaza_a=reemplaza or None)
    except ValueError as e:
        raise HTTPException(400, str(e))
    if r['reindexar']:
        w.reload()
    return {'ok': True, **r}


@app.post('/api/archivos/previa')
@_en_hilo
async def archivos_previa(req: Request):
    """Body: {nombres: [...]}. Qué reemplazaría cada archivo si se sube al libro (no escribe nada)."""
    body = await req.json()
    try:
        return {'archivos': archivos.previa(ws(), list(body.get('nombres') or []))}
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post('/api/archivos/retirar')
@_en_hilo
async def archivos_retirar(req: Request):
    w = ws()
    _sin_trabajos(w)
    body = await req.json()
    try:
        r = (archivos.retirar_comparar(w, body.get('file')) if body.get('comparar')
             else archivos.retirar(w, body.get('file')))
    except ValueError as e:
        raise HTTPException(400, str(e))
    except FileNotFoundError:
        raise HTTPException(404, 'El archivo ya no está en originales/')
    if r['reindexar']:
        w.reload()
    return {'ok': True, **r}


@app.post('/api/archivos/eliminar')
@_en_hilo
async def archivos_eliminar(req: Request):
    """Borra un archivo para siempre. Body: {file, donde: ''|'comparar'|'retirado'} (retirado: file = '<lote>/<archivo>')."""
    w = ws()
    _sin_trabajos(w)
    body = await req.json()
    try:
        r = archivos.eliminar(w, body.get('file'), body.get('donde') or '', body.get('confirmar') or '')
    except ValueError as e:
        raise HTTPException(400, str(e))
    except FileNotFoundError:
        raise HTTPException(404, 'El archivo ya no está')
    except OSError as e:                                   # p. ej. abierto en Excel
        raise HTTPException(409, f'No se pudo eliminar (¿está abierto en Excel?): {e.strerror or e}')
    if r['reindexar']:
        w.reload()
    return {'ok': True, **r}


@app.post('/api/archivos/vaciar-retirados')
def archivos_vaciar_retirados():
    w = ws()
    _sin_trabajos(w)
    try:
        return {'ok': True, **archivos.vaciar_retirados(w)}
    except OSError as e:
        raise HTTPException(409, f'No se pudo vaciar (¿hay un archivo abierto en Excel?): {e.strerror or e}')


# ------------------------------------------------------------------ proyectos y pantalla previa
@app.get('/api/proyecto')
def proyecto_info():
    return Proyecto(ws()).info()


@app.post('/api/proyecto')
@_en_hilo
async def proyecto_guardar(req: Request):
    b = await _body(req)
    try:
        return Proyecto(ws()).guardar(b.get('nombre'), b.get('nota'))
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post('/api/mdc/crear')
@_en_hilo
async def mdc_crear(req: Request):
    b = await _body(req)
    try:
        return Proyecto(ws()).crear(b.get('nombre'), b.get('base'), b.get('modo') or 'copia', b.get('code'), b.get('nota') or '')
    except (ValueError, OSError, RuntimeError) as e:
        raise HTTPException(400, str(e))


@app.get('/api/proyectos')
def proyectos_listar():
    if CATALOGO is None:
        raise HTTPException(503, 'Catálogo de proyectos no inicializado')
    return {'proyectos': CATALOGO.listar(), 'activo': CATALOGO.activo()}


@app.post('/api/proyectos')
def proyectos_crear(body: dict):
    try:
        return {'proyecto': CATALOGO.crear(body.get('nombre'), body.get('nota', ''))}
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post('/api/proyectos/eliminar')
def proyectos_eliminar(body: dict, req: Request = None):
    """Borra un proyecto que no esté abierto (ni el principal). body: {id, confirmar: 'ELIMINAR'}"""
    _anfitrion_o_403(req)
    if CATALOGO is None:
        raise HTTPException(503, 'Catálogo de proyectos no inicializado')
    try:
        return {'ok': True, **CATALOGO.eliminar(body.get('id'), body.get('confirmar', ''))}
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post('/api/proyectos/abrir')
def proyectos_abrir(body: dict, req: Request = None):
    _anfitrion_o_403(req)
    try:
        abrir_workspace(body.get('id'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    return {'ok': True, 'id': body.get('id')}


@app.get('/api/archivos/descargar')
def archivos_descargar(file: str, retirado: str = '', comparar: str = ''):
    """Descarga un xlsx del proyecto (originales/ o, con retirado=<lote>/<archivo>, de _retirados/)."""
    w = ws()
    base = os.path.realpath(w.orig_dir)
    p = os.path.abspath(os.path.join(w.orig_dir, archivos.RETIRADOS, retirado) if retirado
                        else os.path.join(w.orig_dir, archivos.COMPARAR, archivos.nombre_seguro(file)) if comparar
                        else os.path.join(w.orig_dir, archivos.nombre_seguro(file)))
    # dentro de originales/ según la ruta real; se sirve por el camino de trabajo (puede ser el corto C:\MdC_ws)
    if not os.path.realpath(p).startswith(base + os.sep) or not os.path.isfile(p) or not p.lower().endswith(archivos.EXTS):
        raise HTTPException(404, 'Archivo no disponible')
    return FileResponse(p, filename=os.path.basename(p))


@app.get('/api/hoja')
def hoja(sheet: str):
    w = need_ready()
    if sheet not in w.meta:
        raise HTTPException(404, 'Hoja no encontrada')
    return w.sheet_info(sheet)


@app.get('/api/bloque')
def bloque(sheet: str, r0: int, r1: int, c0: int, c1: int, activo: str):
    w = need_ready()
    return JSONResponse({'cells': w.block(sheet, r0, r1, c0, c1, activo)})


@app.get('/api/celda')
def celda(sheet: str, addr: str, activo: str):
    import re
    if not re.fullmatch(r'[A-Za-z]{1,3}[0-9]+', addr or ''):
        raise HTTPException(400, f'Celda inválida: {addr!r}')
    return need_ready().cell_detail(sheet, addr.upper(), activo)


_SIN_CAMBIO = object()


def _operar(actual, op, x):
    """Pegado especial · operación: número → número; fórmula → =(fórmula)·x; vacío cuenta como 0; texto no cambia."""
    if not isinstance(x, (int, float)) or isinstance(x, bool) or op not in ('sumar', 'restar', 'multiplicar', 'dividir'):
        return _SIN_CAMBIO
    if op == 'dividir' and x == 0:
        raise HTTPException(400, 'No se puede dividir por 0.')
    sim = {'sumar': '+', 'restar': '-', 'multiplicar': '*', 'dividir': '/'}[op]
    if isinstance(actual, dict):
        return _SIN_CAMBIO
    if isinstance(actual, str) and actual.startswith('='):
        return f'=({actual[1:]}){sim}{x!r}'
    if actual is None:
        actual = 0
    if not isinstance(actual, (int, float)) or isinstance(actual, bool):
        return _SIN_CAMBIO
    r = {'sumar': actual + x, 'restar': actual - x, 'multiplicar': actual * x, 'dividir': actual / x}[op]
    if isinstance(r, float):
        r = float(f'{r:.15g}')                            # 15 cifras como Excel: 0,1×1,1 = 0,11 (no 0,11000000000000001)
    return int(r) if isinstance(r, float) and r.is_integer() and isinstance(actual, int) and isinstance(x, int) else r


def _copiar_de(actual, origen, destino):
    """Contenido de `origen` llevado a `destino`, con las referencias relativas ajustadas (como Rellenar de Excel)."""
    if isinstance(actual, dict):                         # fórmula matricial: se edita en Excel
        return _SIN_CAMBIO
    if isinstance(actual, str) and actual.startswith('=') and origen.upper() != destino.upper():
        from openpyxl.formula.translate import Translator
        try:
            return Translator(actual, origin=origen.upper()).translate_formula(destino.upper())
        except Exception:                                # noqa: BLE001 (se copia tal cual)
            return actual
    return actual


@app.post('/api/editar')
@_en_hilo
async def editar(req: Request):
    """Body: {sheet, label?, cambios:[{addr, texto, ambito:[codes]}]} o {sheet, cambios:[{addr, code, texto}]}"""
    w = need_ready()
    body = await req.json()
    sheet = body['sheet']
    changes, sin_adaptar = [], []
    origen = body.get('code_origen')                     # MdC del que sale el texto: sus [n] son de ese libro
    for ch in body.get('cambios', []):
        content = ch['contenido'] if 'contenido' in ch else parse_input(ch.get('texto'))
        if ch.get('origen') and isinstance(content, str) and content.startswith('=') and ch['origen'].upper() != ch['addr'].upper():
            from openpyxl.formula.translate import Translator      # pegar: referencias relativas como en Excel
            try:
                content = Translator(content, origin=ch['origen'].upper()).translate_formula(ch['addr'].upper())
            except Exception:                                       # noqa: BLE001 (se pega tal cual)
                pass
        codes = ch.get('ambito') or ([ch['code']] if ch.get('code') else [])
        hoja = ch.get('hoja') or sheet
        propias = None
        if origen in w.codes and any(c != origen for c in codes) and isinstance(content, str) and content.startswith('=') \
                and VINCULO.search(content):
            propias, fuera = para_ambito(w, vis(), origen, hoja, ch['addr'].upper(), content, codes)
            sin_adaptar += fuera
        for code in codes:
            if propias is not None and code not in propias:
                continue                                  # ya lo lee por su vínculo, o no se puede adaptar
            c = content if propias is None else propias[code]
            if ch.get('copiar_de'):                       # rellenar (Ctrl+D / Ctrl+R): cada MdC desde su propia celda
                c = _copiar_de(w.contenido_actual(code, hoja, ch['copiar_de']), ch['copiar_de'], ch['addr'])
                if c is _SIN_CAMBIO:
                    continue
            elif ch.get('operacion'):                       # pegado especial / operar sobre la selección (como Excel)
                actual = w.contenido_actual(code, hoja, ch['addr'])
                if ch.get('saltar_vacias') and actual in (None, ''):
                    continue
                c = _operar(actual, ch['operacion'], ch.get('operando'))
                if c is _SIN_CAMBIO:
                    continue
            changes.append({'code': code, 'addr': ch['addr'], 'content': c, 'sheet': hoja})
    try:
        entry = w.edit(sheet, changes, label=body.get('label', ''))
    except ValueError as e:
        raise HTTPException(400, str(e))
    anexo, anexo_directo = None, None
    if body.get('anexo') and changes:                    # «Editar en: Anexo»: la misma edición, al Anexo del proyecto
        # si el MdC ya tenía ese valor (p. ej. se editó antes sin «Anexo»), igual se pasa al Anexo
        ent = entry or {'id': None, 'label': body.get('label', ''),
                        'cells': [{'code': c['code'], 'sheet': c['sheet'], 'addr': c['addr'], 'after': c['content']}
                                  for c in changes]}
        try:
            anexo_directo = AnexoVivo(w).aplicar_edicion(ent)
            ANEXO_SEGUIR.update(anexo_directo['al_recalcular'])
        except ValueError as e:
            anexo_directo = {'error': str(e)}
        except Exception as e:  # noqa: BLE001 (la edición del MdC ya quedó registrada)
            anexo_directo = {'error': f'No se pudo escribir en el Anexo: {e}'}
    if entry:
        AUTO.programar()
        codes = sorted({c['code'] for c in entry['cells']})
        av = AnexoVivo(w)
        if av.auto():                                     # solo margen: precio exacto al instante → bloque al día ya
            sim = [c for c in codes if av._situacion(c)[0] == 'simulado']
            if sim:
                try:
                    anexo = av.actualizar(sim)
                except ValueError as e:
                    anexo = {'error': str(e)}
    return {'ok': True, 'entrada': entry, 'sincronia': LIB.sincronia(sheet, entry), 'anexo': anexo,
            'anexo_directo': anexo_directo, 'formulas_pisadas': _formulas_pisadas(entry), 'sin_adaptar': sin_adaptar[:20]}


def _formulas_pisadas(entry):
    """Celdas de la edición que tenían fórmula y quedaron con un valor fijo: dejan de seguir a su origen
    (p. ej. un fee del Anexo que ya no sale de PRICING). -> [[código, hoja, celda]] (máx. 20)"""
    es_f = lambda v: isinstance(v, str) and v.startswith('=')
    return [[c['code'], c['sheet'], c['addr']] for c in (entry or {}).get('cells', [])
            if es_f(c.get('before')) and not es_f(c.get('after')) and c.get('after') not in (None, '')][:20]


def _anexo_deshacer(w, eid, rehacer=False):
    try:
        return AnexoVivo(w).deshacer_edicion(eid, rehacer)
    except Exception as e:  # noqa: BLE001 (el MdC ya se deshizo)
        return {'error': str(e)}


@app.get('/api/registro')
def registro():
    w = ws()
    return {'entradas': list(reversed(w.journal[-500:])), 'total': len(w.journal)}


@app.post('/api/registro/{eid}/revertir')
def revertir(eid: str):
    w = ws()
    w.revert(eid)
    AUTO.programar()
    return {'ok': True, 'anexo': _anexo_deshacer(w, eid)}


@app.get('/api/registro.csv')
def registro_csv():
    return Response(ws().journal_csv().encode('utf-8-sig'), media_type='text/csv',
                    headers={'Content-Disposition': 'attachment; filename="registro_cambios_mdc.csv"'})


@app.post('/api/guardar')
@_en_hilo
async def guardar(req: Request):
    w = need_ready()
    body = await req.json() if (await req.body()) else {}
    v = w.save_version(body.get('nota', ''))
    return {'ok': True, 'version': v, 'descarga': f'/api/guardar/descargar?version={v["id"]}'}


class _Flujo:
    """Destino de escritura de zipfile que entrega los bytes por tramos (zip sin archivo temporal en disco)."""
    def __init__(self):
        self.partes, self.pos = [], 0

    def write(self, b):
        self.partes.append(bytes(b))
        self.pos += len(b)
        return len(b)

    def tell(self):
        return self.pos

    def flush(self):
        pass

    def sacar(self):
        b, self.partes = b''.join(self.partes), []
        return b


def zip_en_flujo(rutas, nombres=None, mapa=None, tramo=1 << 20):
    """Genera un .zip con esos archivos, tramo a tramo. Sin comprimir: los xlsx ya vienen comprimidos y así no
    hay que esperar ni ocupar disco (el C: suele andar justo). nombres: {ruta: nombre dentro del zip}; mapa: vínculos
    a reapuntar si se cambió el nombre de un MdC (ver nombres_salida; ese libro se arma en memoria)."""
    import io
    import zipfile
    from .nombres_salida import reapuntar_vinculos
    f = _Flujo()
    with zipfile.ZipFile(f, 'w', zipfile.ZIP_STORED) as z:
        for p in rutas:
            fuente = p
            if mapa and p.lower().endswith(('.xlsx', '.xlsm')):
                b = io.BytesIO()
                if reapuntar_vinculos(p, b, mapa):
                    b.seek(0)
                    fuente = b
            arc = (nombres or {}).get(p) or os.path.basename(p)
            with (open(p, 'rb') if fuente is p else fuente) as src, z.open(arc, 'w', force_zip64=True) as dst:
                while True:
                    b = src.read(tramo)
                    if not b:
                        break
                    dst.write(b)
                    yield f.sacar()
            yield f.sacar()
    yield f.sacar()


@app.get('/api/guardar/descargar')
def guardar_descargar(version: str, nombres: str = '', zip: str = ''):
    """La versión guardada (los MdC + registro_cambios.csv) como descarga del navegador, en un .zip.
    nombres: JSON {código: nombre del archivo dentro del zip}; zip: nombre del .zip (vacío = MdC_version_<id>.zip)."""
    import json
    from .nombres_salida import planificar, nombre_seguro
    w = need_ready()
    v = next((x for x in w.versions if x['id'] == version), None)
    if not v or not os.path.isdir(v['dir']):
        raise HTTPException(404, 'Esa versión ya no está en workspace/salida.')
    rutas = [p for p in v['files'].values() if os.path.isfile(p)]
    csv = os.path.join(v['dir'], 'registro_cambios.csv')
    if os.path.isfile(csv):
        rutas.append(csv)
    if not rutas:
        raise HTTPException(404, 'La versión no tiene archivos.')
    try:
        pedidos = json.loads(nombres) if nombres else {}
    except ValueError:
        pedidos = {}
    clave = {p: c for c, p in v['files'].items()}
    finales, mapa = planificar([(clave.get(p, os.path.basename(p)), os.path.basename(p)) for p in rutas],
                               pedidos if isinstance(pedidos, dict) else {})
    for c in getattr(w, 'codes', ()):                   # vínculos a MdC del proyecto que no van en el zip: igual relativos
        f = w.by_code(c)['file']
        mapa.setdefault(f.lower(), f)
    arc = {p: finales[clave.get(p, os.path.basename(p))] for p in rutas}
    nombre = nombre_seguro(zip, f'MdC_version_{version}.zip')
    return StreamingResponse(zip_en_flujo(rutas, arc, mapa), media_type='application/zip',
                             headers={'Content-Disposition': _adjunto(nombre)})


def _adjunto(nombre):
    """Content-Disposition con el nombre elegido (acentos incluidos) y uno ASCII de respaldo."""
    ascii_ = nombre.encode('ascii', 'ignore').decode().replace('"', '') or 'descarga.zip'
    return f"attachment; filename=\"{ascii_}\"; filename*=UTF-8''{quote(nombre)}"


@app.post('/api/recalcular')
@_en_hilo
async def recalcular(req: Request):
    w = need_ready()
    body = await req.json() if (await req.body()) else {}
    try:
        w.start_recalc(body.get('version'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    return {'ok': True}


@app.get('/api/diferencias')
def diferencias(sheet: str, activo: str):
    return {'items': need_ready().diff_list(sheet, activo)}


@app.get('/api/sim/contexto')
def sim_contexto():
    need_ready()
    return SIM.contexto()


@app.post('/api/sim/aplicar-margen')
@_en_hilo
async def sim_aplicar_margen(req: Request):
    need_ready()
    b = await req.json()
    if not b.get('codes'):
        raise HTTPException(400, 'Marque al menos un MdC en «Editar en».')
    entry = SIM.aplicar_margen(b['codes'], float(b['margen']), b.get('por_ls'))
    AUTO.programar()
    return {'ok': True, 'entrada': entry}


@app.get('/api/sim/palancas')
def sim_palancas():
    return {'palancas': ESC.palancas(need_ready()), 'escenario': ESC.estado()}


@app.post('/api/sim/escenario/simular')
@_en_hilo
async def sim_escenario_simular(req: Request):
    w = need_ready()
    try:
        ESC.simular(w, await req.json())
    except (ValueError, RuntimeError) as e:
        raise HTTPException(400, str(e))
    return {'ok': True}


@app.get('/api/sim/escenario/estado')
def sim_escenario_estado():
    return ESC.estado()


@app.post('/api/sim/escenario/aplicar')
@_en_hilo
async def sim_escenario_aplicar(req: Request):
    w = need_ready()
    try:
        entry = ESC.aplicar(w, await req.json())
    except ValueError as e:
        raise HTTPException(400, str(e))
    AUTO.programar()
    return {'ok': True, 'entrada': entry}


# ------------------------------------------------------------------ libro: revisión, propagación, Anexo 7
def lib():
    if LIB is None:
        raise HTTPException(503, 'Espacio de trabajo no inicializado')
    return LIB


def _lanzar(fn, *args):
    try:
        fn(*args)
    except (ValueError, RuntimeError) as e:
        raise HTTPException(409 if isinstance(e, RuntimeError) else 400, str(e))
    return {'ok': True}


async def _body(req):
    return (await req.json()) if (await req.body()) else {}


@app.get('/api/libro/estado')
def libro_estado():
    L = lib()
    w = ws()
    pend = w.pending_by_code() if w.ready else {}
    return {'tarea': L.estado(), 'fuentes': L.fuentes(), 'bases': L.bases(),
            'candidatos_base': L.todos_candidatos(), 'anexos': L.anexos(), 'maestro': 'IND',
            'codigos': ['IND', 'BLQ', 'B12', 'B13', 'B23', 'T123'],
            'pendientes': {c: p['celdas'] for c, p in pend.items() if p['celdas']},
            'libreoffice': w.puede_recalcular(),
            'estructura_t123': ESTR.resumen(w) if w.ready else None}


@app.get('/api/libro/resultado/{nombre}')
def libro_resultado(nombre: str):
    if nombre not in ('revision', 'propagacion', 'anexo', 'flujo', 'comparar'):
        raise HTTPException(404, 'Resultado desconocido')
    return {'resultado': lib().cargar(nombre)}


@app.post('/api/libro/revisar')
@_en_hilo
async def libro_revisar(req: Request):
    return _lanzar(lib().revisar, (await _body(req)).get('fuente'))


@app.post('/api/libro/base')
@_en_hilo
async def libro_base(req: Request):
    b = await _body(req)
    return _lanzar(lib().fijar_base, b.get('ruta'), b.get('origen'))


@app.post('/api/libro/propagar/revisar')
@_en_hilo
async def libro_propagar_revisar(req: Request):
    return _lanzar(lib().detectar, await _body(req))


@app.post('/api/libro/propagar/registrar')
@_en_hilo
async def libro_propagar_registrar(req: Request):
    b = await _body(req)
    need_ready()
    try:
        r = lib().registrar_propagacion(b.get('destinos'), b.get('forzar'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    AUTO.programar()
    return {'ok': True, **r}


@app.post('/api/libro/anexo')
@_en_hilo
async def libro_anexo(req: Request):
    return _lanzar(lib().generar_anexo, await _body(req))


@app.post('/api/libro/actualizar-todo')
@_en_hilo
async def libro_actualizar_todo(req: Request):
    need_ready()
    return _lanzar(lib().actualizar_todo, await _body(req))


# ------------------------------------------------------------------ colores y comentarios
@app.get('/api/formato')
def formato(sheet: str, code: str):
    """Colores y comentarios de Excel de la hoja en ese MdC, y las notas de la app."""
    w = need_ready()
    try:
        f = w.formato(code, sheet)
    except KeyError:
        raise HTTPException(404, 'MdC no encontrado')
    excel, n_cf, por_regla = f['excel'], 0, []
    try:                                                   # formato condicional con los valores vigentes
        from .condicional import superponer
        cf, _st = w.formato_cf(code, sheet)
        excel, n_cf, por_regla = superponer(excel, cf), len(cf), sorted(cf)
    except Exception as err:                               # noqa: BLE001 (un error de regla no debe tumbar la vista)
        print('formato condicional:', sheet, err)
    return {**f, 'excel': excel, 'condicional': n_cf, 'por_regla': por_regla, 'notas': w.notas(code, sheet)}


@app.post('/api/notas')
@_en_hilo
async def notas_anotar(req: Request):
    """Body: {claves:[códigos o 'archivo:<nombre>'], sheet, celdas:[...], color?: '#rrggbb'|'' , nota?: texto|''}"""
    b = await _body(req)
    claves, celdas = b.get('claves') or [], b.get('celdas') or []
    if not claves or not celdas or not b.get('sheet'):
        raise HTTPException(400, 'Faltan MdC, hoja o celdas.')
    if len(celdas) > 5000:
        raise HTTPException(400, 'Seleccione menos de 5.000 celdas.')
    color = b.get('color')
    if color and not __import__('re').fullmatch(r'#[0-9A-Fa-f]{6}', color):
        raise HTTPException(400, 'Color no válido')
    ws().anotar(claves, b['sheet'], celdas, color, b.get('nota'))
    return {'ok': True}


@app.get('/api/notas.csv')
def notas_csv():
    import csv as _csv
    import io as _io
    buf = _io.StringIO()
    wr = _csv.writer(buf, delimiter=';')
    wr.writerow(['MdC / archivo', 'Hoja', 'Celda', 'Color', 'Comentario', 'Fecha'])
    for clave, hojas in ws().notas().items():
        for hoja, celdas in hojas.items():
            for a, e in sorted(celdas.items()):
                wr.writerow([clave, hoja, a, e.get('color', ''), e.get('nota', ''), e.get('ts', '')])
    return Response(buf.getvalue().encode('utf-8-sig'), media_type='text/csv',
                    headers={'Content-Disposition': 'attachment; filename="notas_mdc_studio.csv"'})


@app.get('/api/visor/formato')
def visor_formato(id: str, sheet: str):
    w = ws()
    f = _vis(vis().formato, id, sheet)
    return {**f, 'notas': w.notas('archivo:' + id.split(':', 1)[-1].split('/')[-1], sheet)}


# ------------------------------------------------------------------ panel derecho: otro libro al lado
def vis():
    if VIS is None:
        raise HTTPException(503, 'Espacio de trabajo no inicializado')
    return VIS


def _vis(fn, *a):
    try:
        return fn(*a)
    except (ValueError, KeyError) as e:
        raise HTTPException(400, str(e))


@app.get('/api/lado/diferencias')
def lado_diferencias(code: str, otro: str, sheet: str):
    """Comparar lado a lado: celdas distintas de una hoja entre un MdC del proyecto y otro libro (ver app/lado.py)."""
    from . import lado
    w = need_ready()
    try:
        return lado.diferencias(w, vis(), code, otro, sheet)
    except (ValueError, KeyError) as e:
        raise HTTPException(400, str(e))


@app.get('/api/visor/libros')
def visor_libros():
    return {'libros': vis().libros()}


@app.get('/api/visor/hojas')
def visor_hojas(id: str):
    return {'hojas': _vis(vis().hojas, id)}


@app.get('/api/visor/bloque')
def visor_bloque(id: str, sheet: str, r0: int, r1: int, c0: int, c1: int):
    return JSONResponse({'cells': _vis(vis().bloque, id, sheet, r0, r1, c0, c1)})


@app.post('/api/visor/editar')
@_en_hilo
async def visor_editar(req: Request):
    b = await _body(req)
    cambios = b.get('cambios') or [{'addr': b.get('addr', ''), 'texto': b.get('texto')}]
    return _vis(vis().editar, b.get('id'), b.get('sheet'), cambios, bool(b.get('crudo')))


@app.post('/api/visor/descartar')
@_en_hilo
async def visor_descartar(req: Request):
    return _vis(vis().descartar, (await _body(req)).get('id'))


@app.post('/api/visor/guardar')
@_en_hilo
async def visor_guardar(req: Request):
    b = await _body(req)
    _sin_trabajos(ws())
    return _vis(vis().guardar, b.get('id'))


@app.post('/api/abrir-excel')
@_en_hilo
async def abrir_excel(req: Request):
    """Abre un archivo del proyecto en el Excel del equipo donde corre la app."""
    b = await _body(req)
    try:
        return {'ok': True, 'mensaje': abrir_en_excel(CMP.ruta(ws(), b.get('id')))}
    except (ValueError, RuntimeError, OSError) as e:
        raise HTTPException(400, str(e))


@app.post('/api/archivos/releer')
def archivos_releer():
    """Vuelve a leer los MdC (p. ej. después de editarlos y guardarlos en Excel)."""
    w = ws()
    _sin_trabajos(w)
    w.reload()
    return {'ok': True}


# ------------------------------------------------------------------ comparar
@app.get('/api/comparar/fuentes')
def comparar_fuentes():
    return {'fuentes': CMP.fuentes(ws())}


@app.post('/api/comparar/mdc')
@_en_hilo
async def comparar_mdc(req: Request):
    b = await _body(req)
    w, L = ws(), lib()
    try:
        pa, pb = CMP.ruta(w, b.get('a')), CMP.ruta(w, b.get('b'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    if pa == pb:
        raise HTTPException(400, 'Elija dos archivos distintos.')

    def tarea():
        L._log('Leyendo los dos libros (en otro proceso: la app sigue disponible)…')
        r = procesos.en_proceso(CMP.comparar_mdc_aparte, pa, pb)
        r['a_id'], r['b_id'], r['fecha'] = b.get('a'), b.get('b'), __import__('app.model', fromlist=['now_iso']).now_iso()
        L.guardar('comparar', r)
        L._log(f'{r["n_celdas"]} celdas distintas en {len(r["por_hoja"])} hojas · {len(r["precios"])} líneas con Fee A1 distinto')
    return _lanzar(L.lanzar, 'comparar', tarea)


@app.post('/api/comparar/dimensionado')
@_en_hilo
async def comparar_dimensionado(req: Request):
    b = await _body(req)
    w = ws()
    try:
        pd, pm = CMP.ruta(w, b.get('dim')), CMP.ruta(w, b.get('mdc'))
        code = next((m['code'] for m in w.mdcs if os.path.abspath(m['path']) == pm), b.get('code'))
        res = CMP.comparar_dimensionado(pd, pm, code)
        if res.get('aviso_t123'):                        # solo si el Integral del proyecto no calza en las filas de Mesa
            est = ESTR.del_proyecto(w) if w.ready and code == 'T123' and pm == os.path.abspath(w.by_code('T123')['path']) else None
            res['aviso_t123'] = est is None or any(est.k(r, c) != 0 for r in range(3, 25) for c in range(22, 82))
        return res
    except (ValueError, KeyError) as e:
        raise HTTPException(400, str(e))


@app.get('/api/descargar')
def descargar(ruta: str):
    """Descarga un archivo generado (solo dentro de workspace/salida)."""
    w = ws()
    p = os.path.abspath(ruta)
    base = os.path.realpath(w.out_dir)
    if not os.path.realpath(p).startswith(base + os.sep) or not os.path.isfile(p) or not p.lower().endswith('.xlsx'):
        raise HTTPException(404, 'Archivo no disponible')
    return FileResponse(p, filename=os.path.basename(p),
                        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def run(workspace, host='127.0.0.1', port=8765, open_browser=True, red=False):
    global CATALOGO, ACC
    os.makedirs(workspace, exist_ok=True)
    ACC = Acceso(workspace)
    ACC.red = red
    CATALOGO = CatalogoProyectos(workspace)
    metricas.configurar(workspace)                    # tiempos de uso: <workspace>/metricas/
    abrir_workspace(CATALOGO.activo())
    if open_browser:
        threading.Timer(1.5, lambda: webbrowser.open(f'http://127.0.0.1:{port}/')).start()
    import uvicorn
    uvicorn.run(app, host=host, port=port, log_level='warning')
