import os
import threading
import webbrowser

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

from . import archivos
from .libro import Libro
from .proyecto import Proyecto
from . import comparar as CMP
from .visor import Visor, abrir_en_excel
from .dependencias import Grafo
from .anexo_vivo import AnexoVivo
from .catalogo_proyectos import CatalogoProyectos
from .model import Workspace, parse_input
from .sim import Simulador

HERE = os.path.dirname(os.path.abspath(__file__))
app = FastAPI(title='MdC Studio')
WS: Workspace = None
SIM: Simulador = None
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

    def _correr(self, w):
        import time
        self.cuando = None
        if w is not WS:                                   # se cambió de proyecto
            return
        j = w.recalc_job
        if j.running and getattr(j, 'firma', None) is not None and w._firma() != j.firma \
                and j.motor == 'LibreOffice' and j.progreso()[0] < self.REINICIAR_HASTA:
            w.cancelar_recalc()                           # hubo más ediciones al poco de empezar: todo junto
            for _ in range(40):
                if not j.running:
                    break
                time.sleep(.25)
        if w.index_job.running or j.running or (LIB is not None and LIB.job['running']):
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
    while w is WS and not w.ready:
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


def anexo_auto(w, codes):
    """Si está activo «Anexo al día», actualiza en el Anexo del proyecto los bloques de esos MdC."""
    try:
        av = AnexoVivo(w)
        if av.auto():
            r = av.actualizar(codes)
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
        w = Workspace(str(carpeta))
        WS, SIM, LIB, VIS, DEP = w, Simulador(w), Libro(w), Visor(w), w.grafo()
        threading.Thread(target=_precargar_grafos, args=(w,), daemon=True).start()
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
    return FileResponse(os.path.join(HERE, 'static', 'index.html'))


app.mount('/static', StaticFiles(directory=os.path.join(HERE, 'static')), name='static')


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
            'cambios': len(w.journal), 'versiones': w.versions[-10:],
            'pendientes': w.pending_by_code() if w.ready else {},
            'libreoffice': w.puede_recalcular(), 'recalculador': w.recalculador(), 'workspace': w.root}


# ------------------------------------------------------------------ archivos del espacio de trabajo
def _sin_trabajos(w):
    if w.index_job.running or w.recalc_job.running or (LIB is not None and LIB.job['running']):
        raise HTTPException(409, 'Hay un indexado o recálculo en curso; espere a que termine.')


@app.post('/api/dependencias')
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
async def anexo_vivo_actualizar(req: Request):
    b = await _body(req)
    w = need_ready()
    _sin_trabajos(w)
    try:
        return AnexoVivo(w).actualizar(b.get('codes') or None)
    except ValueError as err:
        raise HTTPException(400, str(err))


@app.post('/api/anexo-vivo/liberar')
async def anexo_vivo_liberar(req: Request):
    b = await _body(req)
    try:
        return AnexoVivo(need_ready()).liberar(b.get('code'))
    except (ValueError, KeyError) as err:
        raise HTTPException(400, str(err))


@app.post('/api/anexo-vivo/auto')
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
async def rehacer(req: Request):
    """Ctrl+Y: vuelve a aplicar una entrada deshecha (la misma, con su id)."""
    w = need_ready()
    b = await _body(req)
    try:
        e = w.rehacer(b.get('entrada') or {})
    except ValueError as err:
        raise HTTPException(400, str(err))
    AUTO.programar()
    return {'ok': True, 'entrada': e}


@app.post('/api/auto-recalc')
async def auto_recalc_cambiar(req: Request):
    w = ws()
    b = await _body(req)
    cfg = w._load_json('config_app.json', {}) or {}
    cfg['auto_recalc'] = bool(b.get('activo'))
    w._save_json('config_app.json', cfg)
    if cfg['auto_recalc']:
        AUTO.programar(1)
    return {'activo': AUTO.activo(w)}


@app.get('/api/archivos')
def archivos_listar():
    return archivos.listar(ws())


@app.post('/api/archivos/subir')
def archivos_subir(files: list[UploadFile] = File(...), comparar: str = Form('')):
    """Sube uno o varios xlsx/xlsm a originales/. El anterior del mismo escenario va a _retirados/.
    Con comparar=1 van a originales/_comparar/ (no entran al libro ni reemplazan a nadie)."""
    w = ws()
    _sin_trabajos(w)
    try:
        r = archivos.recibir(w, [(f.filename, f.file) for f in files], comparar=comparar in ('1', 'true', 'si'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    if r['reindexar']:
        w.reload()
    return {'ok': True, **r}


@app.post('/api/archivos/retirar')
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


# ------------------------------------------------------------------ proyectos y pantalla previa
@app.get('/api/proyecto')
def proyecto_info():
    return Proyecto(ws()).info()


@app.post('/api/proyecto')
async def proyecto_guardar(req: Request):
    b = await _body(req)
    try:
        return Proyecto(ws()).guardar(b.get('nombre'), b.get('nota'))
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post('/api/mdc/crear')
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


@app.post('/api/proyectos/abrir')
def proyectos_abrir(body: dict):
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
    p = os.path.realpath(os.path.join(w.orig_dir, archivos.RETIRADOS, retirado) if retirado
                         else os.path.join(w.orig_dir, archivos.COMPARAR, archivos.nombre_seguro(file)) if comparar
                         else os.path.join(w.orig_dir, archivos.nombre_seguro(file)))
    if not p.startswith(base + os.sep) or not os.path.isfile(p) or not p.lower().endswith(archivos.EXTS):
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
    return int(r) if isinstance(r, float) and r.is_integer() and isinstance(actual, int) and isinstance(x, int) else r


@app.post('/api/editar')
async def editar(req: Request):
    """Body: {sheet, label?, cambios:[{addr, texto, ambito:[codes]}]} o {sheet, cambios:[{addr, code, texto}]}"""
    w = need_ready()
    body = await req.json()
    sheet = body['sheet']
    changes = []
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
        for code in codes:
            c = content
            if ch.get('operacion'):                       # pegado especial con operación (como Excel)
                c = _operar(w.contenido_actual(code, hoja, ch['addr']), ch['operacion'], ch.get('operando'))
                if c is _SIN_CAMBIO:
                    continue
            changes.append({'code': code, 'addr': ch['addr'], 'content': c, 'sheet': hoja})
    try:
        entry = w.edit(sheet, changes, label=body.get('label', ''))
    except ValueError as e:
        raise HTTPException(400, str(e))
    anexo = None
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
    return {'ok': True, 'entrada': entry, 'sincronia': LIB.sincronia(sheet, entry), 'anexo': anexo}


@app.get('/api/registro')
def registro():
    w = ws()
    return {'entradas': list(reversed(w.journal[-500:])), 'total': len(w.journal)}


@app.post('/api/registro/{eid}/revertir')
def revertir(eid: str):
    ws().revert(eid)
    AUTO.programar()
    return {'ok': True}


@app.get('/api/registro.csv')
def registro_csv():
    return Response(ws().journal_csv().encode('utf-8-sig'), media_type='text/csv',
                    headers={'Content-Disposition': 'attachment; filename="registro_cambios_mdc.csv"'})


@app.post('/api/guardar')
async def guardar(req: Request):
    w = need_ready()
    body = await req.json() if (await req.body()) else {}
    v = w.save_version(body.get('nota', ''))
    return {'ok': True, 'version': v}


@app.post('/api/recalcular')
async def recalcular(req: Request):
    w = need_ready()
    body = await req.json() if (await req.body()) else {}
    try:
        w.start_recalc(body.get('version'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    return {'ok': True}


@app.get('/api/panel')
def panel():
    return need_ready().panel()


@app.get('/api/diferencias')
def diferencias(sheet: str, activo: str):
    return {'items': need_ready().diff_list(sheet, activo)}


@app.post('/api/corregir/realinear')
async def realinear(req: Request):
    w = need_ready()
    body = await req.json()
    entry = w.fix_realign(body['code'], body['ref'])
    return {'ok': True, 'entrada': entry}


@app.get('/api/sim/contexto')
def sim_contexto():
    need_ready()
    return SIM.contexto()


@app.post('/api/sim/aplicar-margen')
async def sim_aplicar_margen(req: Request):
    need_ready()
    b = await req.json()
    if not b.get('codes'):
        raise HTTPException(400, 'Marque al menos un MdC en «Editar en».')
    entry = SIM.aplicar_margen(b['codes'], float(b['margen']), b.get('por_ls'))
    AUTO.programar()
    return {'ok': True, 'entrada': entry}


@app.post('/api/sim/aplicar-parametro')
async def sim_aplicar_parametro(req: Request):
    need_ready()
    b = await req.json()
    if not b.get('codes'):
        raise HTTPException(400, 'Marque al menos un MdC en «Editar en».')
    try:
        entry = SIM.aplicar_parametro(b['id'], b['codes'], float(b['valor']))
    except (StopIteration, ValueError) as e:
        raise HTTPException(400, str(e))
    AUTO.programar()
    return {'ok': True, 'entrada': entry}


# ------------------------------------------------------------------ libro: revisión, propagación, Anexo 7, trazabilidad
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
            'libreoffice': w.puede_recalcular()}


@app.get('/api/libro/resultado/{nombre}')
def libro_resultado(nombre: str):
    if nombre not in ('revision', 'propagacion', 'anexo', 'trazabilidad', 'flujo', 'comparar'):
        raise HTTPException(404, 'Resultado desconocido')
    return {'resultado': lib().cargar(nombre)}


@app.post('/api/libro/revisar')
async def libro_revisar(req: Request):
    return _lanzar(lib().revisar, (await _body(req)).get('fuente'))


@app.post('/api/libro/base')
async def libro_base(req: Request):
    b = await _body(req)
    return _lanzar(lib().fijar_base, b.get('ruta'), b.get('origen'))


@app.post('/api/libro/propagar/revisar')
async def libro_propagar_revisar(req: Request):
    return _lanzar(lib().detectar, await _body(req))


@app.post('/api/libro/propagar/registrar')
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
async def libro_anexo(req: Request):
    return _lanzar(lib().generar_anexo, await _body(req))


@app.post('/api/libro/actualizar-todo')
async def libro_actualizar_todo(req: Request):
    need_ready()
    return _lanzar(lib().actualizar_todo, await _body(req))


@app.post('/api/libro/trazabilidad')
async def libro_trazabilidad(req: Request):
    return _lanzar(lib().trazar, (await _body(req)).get('fuente'))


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
async def visor_editar(req: Request):
    b = await _body(req)
    return _vis(vis().editar, b.get('id'), b.get('sheet'), b.get('addr', ''), b.get('texto'))


@app.post('/api/visor/descartar')
async def visor_descartar(req: Request):
    return _vis(vis().descartar, (await _body(req)).get('id'))


@app.post('/api/visor/guardar')
async def visor_guardar(req: Request):
    b = await _body(req)
    _sin_trabajos(ws())
    return _vis(vis().guardar, b.get('id'), bool(b.get('reemplazar')))


@app.post('/api/abrir-excel')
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
        r = CMP.comparar_mdc(pa, pb, log=L._log)
        r['a_id'], r['b_id'], r['fecha'] = b.get('a'), b.get('b'), __import__('app.model', fromlist=['now_iso']).now_iso()
        L.guardar('comparar', r)
        L._log(f'{r["n_celdas"]} celdas distintas en {len(r["por_hoja"])} hojas · {len(r["precios"])} líneas con Fee A1 distinto')
    return _lanzar(L.lanzar, 'comparar', tarea)


@app.post('/api/comparar/dimensionado')
async def comparar_dimensionado(req: Request):
    b = await _body(req)
    w = ws()
    try:
        pd, pm = CMP.ruta(w, b.get('dim')), CMP.ruta(w, b.get('mdc'))
        code = next((m['code'] for m in w.mdcs if os.path.abspath(m['path']) == pm), b.get('code'))
        return CMP.comparar_dimensionado(pd, pm, code)
    except (ValueError, KeyError) as e:
        raise HTTPException(400, str(e))


@app.get('/api/descargar')
def descargar(ruta: str):
    """Descarga un archivo generado (solo dentro de workspace/salida)."""
    w = ws()
    p = os.path.realpath(ruta)
    base = os.path.realpath(w.out_dir)
    if not p.startswith(base + os.sep) or not os.path.isfile(p) or not p.lower().endswith('.xlsx'):
        raise HTTPException(404, 'Archivo no disponible')
    return FileResponse(p, filename=os.path.basename(p),
                        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def run(workspace, host='127.0.0.1', port=8765, open_browser=True):
    global CATALOGO
    os.makedirs(workspace, exist_ok=True)
    CATALOGO = CatalogoProyectos(workspace)
    abrir_workspace(CATALOGO.activo())
    if open_browser:
        threading.Timer(1.5, lambda: webbrowser.open(f'http://{host}:{port}/')).start()
    import uvicorn
    uvicorn.run(app, host=host, port=port, log_level='warning')
