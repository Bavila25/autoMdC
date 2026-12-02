import os
import threading
import webbrowser

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

from . import archivos
from .model import Workspace, parse_input
from .sim import Simulador

HERE = os.path.dirname(os.path.abspath(__file__))
app = FastAPI(title='MdC Studio')
WS: Workspace = None
SIM: Simulador = None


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
            'recalculo': w.recalc_job.as_dict(), 'hojas': sheets,
            'cambios': len(w.journal), 'versiones': w.versions[-10:],
            'pendientes': w.pending_by_code() if w.ready else {},
            'libreoffice': bool(w.soffice_path()), 'workspace': w.root}


# ------------------------------------------------------------------ archivos del espacio de trabajo
def _sin_trabajos(w):
    if w.index_job.running or w.recalc_job.running:
        raise HTTPException(409, 'Hay un indexado o recálculo en curso; espere a que termine.')


@app.get('/api/archivos')
def archivos_listar():
    return archivos.listar(ws())


@app.post('/api/archivos/subir')
def archivos_subir(files: list[UploadFile] = File(...)):
    """Sube uno o varios xlsx/xlsm a originales/. El anterior del mismo escenario va a _retirados/."""
    w = ws()
    _sin_trabajos(w)
    try:
        r = archivos.recibir(w, [(f.filename, f.file) for f in files])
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
        r = archivos.retirar(w, body.get('file'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    except FileNotFoundError:
        raise HTTPException(404, 'El archivo ya no está en originales/')
    if r['reindexar']:
        w.reload()
    return {'ok': True, **r}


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
    return need_ready().cell_detail(sheet, addr.upper(), activo)


@app.post('/api/editar')
async def editar(req: Request):
    """Body: {sheet, label?, cambios:[{addr, texto, ambito:[codes]}]} o {sheet, cambios:[{addr, code, texto}]}"""
    w = need_ready()
    body = await req.json()
    sheet = body['sheet']
    changes = []
    for ch in body.get('cambios', []):
        content = parse_input(ch.get('texto'))
        codes = ch.get('ambito') or ([ch['code']] if ch.get('code') else [])
        for code in codes:
            changes.append({'code': code, 'addr': ch['addr'], 'content': content})
    try:
        entry = w.edit(sheet, changes, label=body.get('label', ''))
    except ValueError as e:
        raise HTTPException(400, str(e))
    return {'ok': True, 'entrada': entry}


@app.get('/api/registro')
def registro():
    w = ws()
    return {'entradas': list(reversed(w.journal[-500:])), 'total': len(w.journal)}


@app.post('/api/registro/{eid}/revertir')
def revertir(eid: str):
    ws().revert(eid)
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
    return {'ok': True, 'entrada': entry}


def run(workspace, host='127.0.0.1', port=8765, open_browser=True):
    global WS, SIM
    WS = Workspace(workspace)
    SIM = Simulador(WS)
    WS.start_index()
    if open_browser:
        threading.Timer(1.5, lambda: webbrowser.open(f'http://{host}:{port}/')).start()
    import uvicorn
    uvicorn.run(app, host=host, port=port, log_level='warning')
