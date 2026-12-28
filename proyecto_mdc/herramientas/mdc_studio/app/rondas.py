"""Vista «Comparativa»: rondas guardadas (zip, carpeta o los MdC del proyecto), comparación en segundo plano,
notas del usuario e informe en Excel. El análisis está en comparativa.py y el Excel en rondas_excel.py.

Las rondas viven aparte de los proyectos, en <workspace>/rondas/: no entran al libro ni reemplazan a nadie.
  rondas/<id>/ronda.json + f00.xlsx, f01.xlsx…    (nombres cortos: la ruta larga de Windows no molesta)
  rondas/_cache/                                  libros leídos y diferencias, por md5
  rondas/_informes/<a>__<b>/                      informe.json, celdas.json, notas.json
"""
import datetime
import json
import os
import re
import shutil
import threading
import unicodedata
import uuid
import zipfile

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse

from . import metricas
from . import archivos as AR, cachepk, comparativa as K
from .model import Workspace, copiar_liviano, md5, now_iso

MAX_ARCHIVOS, MAX_BYTES = 60, 1500 * 1024 * 1024         # por ronda, ya descomprimido
CACHE_MAX = 60                                           # libros y pares en caché (≈ 5 MB cada libro)
VIEJA = re.compile(r'^(olds?|anterior(es)?|backup|respaldo|_?retirados|hist[oó]rico|versiones? anterior(es)?)$', re.I)
USOS = ('si', 'ref', 'no')                               # se compara / solo referencia / no se usa
NOMBRE = {**K.NOMBRE, 'ANEXO': 'Anexo 7'}


def _nfc(s):
    return unicodedata.normalize('NFC', s or '')


def _nombre_zip(i):
    """Nombre de la entrada del zip; los zip sin marca UTF-8 llegan mal decodificados (cp437)."""
    n = i.filename
    if not i.flag_bits & 0x800:
        try:
            n = n.encode('cp437').decode('utf-8')
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return _nfc(n.replace('\\', '/'))


def _interesa(ruta):
    b = ruta.rsplit('/', 1)[-1]
    return b.lower().endswith(AR.EXTS) and not b.startswith(('~$', '.')) and '__MACOSX' not in ruta


def titulo(r):
    base = f'Ronda {r["numero"]}' if r.get('numero') else ''
    return ' · '.join(x for x in (base, r.get('nombre')) if x) or 'Ronda sin número'


def _etiqueta_ref(f):
    m = K.margen_nombre(f['nombre'])
    return f'{NOMBRE.get(f["code"], f["nombre"][:40])}{f" Mg{m}" if m else ""}'


def _elegir(fs):
    """Qué archivo se compara por cada MdC: ni los de carpetas viejas (OLD) ni las copias, y el de mayor margen en el
    nombre. Los demás quedan de referencia. El usuario puede cambiarlo."""
    for f in fs:
        f['uso'] = 'no'
        f['motivo'] = ('está en una carpeta de versiones viejas' if f['vieja'] else
                       '' if f['code'] else 'no se reconoce qué MdC es por su nombre' if f['tipo'] == 'mdc' else 'no es un MdC ni el Anexo')
    for code in NOMBRE:
        cand = [f for f in fs if f['code'] == code and not f['vieja']] or [f for f in fs if f['code'] == code]
        cand.sort(key=lambda f: (f['nombre'].lower().startswith('copia'), -(K.margen_nombre(f['nombre']) or 0), len(f['nombre'])))
        for i, f in enumerate(cand):
            f['uso'] = 'si' if i == 0 else 'ref' if code != 'ANEXO' else 'no'
            f['motivo'] = '' if i == 0 else 'hay otro archivo del mismo MdC'


class Rondas:
    def __init__(self, raiz):
        self.raiz = os.path.join(os.path.abspath(raiz), 'rondas')
        self.cache = os.path.join(self.raiz, '_cache')
        self.informes = os.path.join(self.raiz, '_informes')
        self.lock = threading.RLock()
        self.tarea = {'corriendo': False, 'pct': 0, 'msg': '', 'error': None, 'a': None, 'b': None}

    # ------------------------------------------------------------------ rondas
    def _dir(self, rid):
        if not re.fullmatch(r'[0-9a-f]{12}', rid or ''):
            raise ValueError('Ronda no válida')
        return os.path.join(self.raiz, rid)

    def leer(self, rid):
        try:
            with open(os.path.join(self._dir(rid), 'ronda.json'), encoding='utf-8') as fh:
                return json.load(fh)
        except FileNotFoundError:
            raise ValueError('Esa ronda ya no existe')

    @staticmethod
    def _json(ruta, datos):
        tmp = f'{ruta}.{uuid.uuid4().hex[:6]}.tmp'
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(datos, fh, ensure_ascii=False, indent=1, default=str)
        os.replace(tmp, ruta)

    def listar(self):
        out = []
        if os.path.isdir(self.raiz):
            for d in os.listdir(self.raiz):
                if re.fullmatch(r'[0-9a-f]{12}', d) and os.path.isfile(os.path.join(self.raiz, d, 'ronda.json')):
                    out.append(self.leer(d))
        return sorted(out, key=lambda r: r['fecha'], reverse=True)

    def crear(self, entradas, numero='', nombre='', origen=''):
        """entradas: [(ruta dentro del zip o carpeta, función que escribe el archivo en un destino)]."""
        entradas = [(r, f) for r, f in entradas if _interesa(r)]
        if not entradas:
            raise ValueError('No hay ningún libro de Excel (.xlsx o .xlsm) ahí.')
        if len(entradas) > MAX_ARCHIVOS:
            raise ValueError(f'Son {len(entradas)} libros; el máximo por ronda es {MAX_ARCHIVOS}. Suba solo la carpeta de la ronda.')
        rid = uuid.uuid4().hex[:12]
        d = self._dir(rid)
        os.makedirs(d)
        try:
            fs, total = [], 0
            for i, (ruta, escribir) in enumerate(entradas):
                f = f'f{i:02d}{os.path.splitext(ruta)[1].lower()}'
                p = os.path.join(d, f)
                escribir(p)
                total += os.path.getsize(p)
                if total > MAX_BYTES:
                    raise ValueError('La ronda pesa demasiado (más de 1,5 GB descomprimida).')
                fs.append(self._ficha(ruta, f, p))
            _elegir(fs)
            if not any(x['tipo'] == 'mdc' for x in fs):
                raise ValueError('No se reconoció ningún MdC (libros con las hojas PRICING y Dimensionamiento).')
            r = {'id': rid, 'numero': str(numero or '').strip()[:12], 'nombre': str(nombre or '').strip()[:80],
                 'origen': str(origen)[:200], 'fecha': now_iso(), 'bytes': total, 'archivos': fs}
            self._json(os.path.join(d, 'ronda.json'), r)
            return r
        except BaseException:
            shutil.rmtree(d, ignore_errors=True)
            raise

    @staticmethod
    def _ficha(ruta, f, p):
        cl = AR.clasificar(p)
        base = ruta.rsplit('/', 1)[-1]
        code = AR._escenario_de(None, base) if cl['tipo'] == 'mdc' else 'ANEXO' if cl['tipo'] == 'anexo' else None
        return {'archivo': f, 'nombre': base, 'ruta': ruta, 'tipo': cl['tipo'], 'code': code if code in NOMBRE else None,
                'bytes': os.path.getsize(p), 'md5': md5(p), 'vieja': any(VIEJA.match(x.strip()) for x in ruta.split('/')[:-1])}

    def desde_zip(self, fh, numero='', nombre='', origen=''):
        try:
            z = zipfile.ZipFile(fh)
        except zipfile.BadZipFile:
            raise ValueError('El archivo no es un .zip válido (¿se descargó completo?).')
        with z:
            infos = [(i, _nombre_zip(i)) for i in z.infolist() if not i.is_dir()]
            if sum(i.file_size for i, n in infos if _interesa(n)) > MAX_BYTES:
                raise ValueError('La ronda pesa demasiado (más de 1,5 GB descomprimida).')

            def extrae(i):
                def escribir(p):                          # el nombre del zip nunca se usa como ruta en disco
                    with z.open(i) as src, open(p, 'wb') as dst:
                        shutil.copyfileobj(src, dst, 1 << 20)
                return escribir
            return self.crear([(n, extrae(i)) for i, n in infos], numero, nombre, origen)

    def editar(self, rid, b):
        with self.lock:
            r = self.leer(rid)
            for k, n in (('numero', 12), ('nombre', 80)):
                if k in b:
                    r[k] = str(b[k] or '').strip()[:n]
            for x in b.get('archivos') or []:
                f = next((f for f in r['archivos'] if f['archivo'] == x.get('archivo')), None)
                if not f:
                    continue
                if x.get('code') in NOMBRE and f['tipo'] == ('anexo' if x['code'] == 'ANEXO' else 'mdc'):
                    f['code'] = x['code']
                if x.get('uso') in USOS:
                    f['uso'] = x['uso']
                if f['uso'] == 'si':
                    if not f['code']:
                        raise ValueError(f'Diga qué MdC es «{f["nombre"]}» antes de compararlo.')
                    for o in r['archivos']:               # uno solo por MdC
                        if o is not f and o['code'] == f['code'] and o['uso'] == 'si':
                            o['uso'] = 'ref' if o['tipo'] == 'mdc' else 'no'
            self._json(os.path.join(self._dir(rid), 'ronda.json'), r)
            return r

    def eliminar(self, rid):
        d = self._dir(rid)
        self.leer(rid)
        if self.tarea['corriendo'] and rid in (self.tarea['a'], self.tarea['b']):
            raise ValueError('Esa ronda se está comparando ahora.')
        shutil.rmtree(d)
        if os.path.isdir(self.informes):
            for x in os.listdir(self.informes):
                if rid in x.split('__'):
                    shutil.rmtree(os.path.join(self.informes, x), ignore_errors=True)

    # ------------------------------------------------------------------ comparar
    def _dir_informe(self, a, b):
        self._dir(a), self._dir(b)                        # valida los ids
        return os.path.join(self.informes, f'{a}__{b}')

    @staticmethod
    def _usa(r, uso='si'):
        return {f['code']: f for f in r['archivos'] if f.get('uso') == uso and f['code']}

    @staticmethod
    def _firma(a, b):
        return [[sorted([f['code'], f['md5'], f['uso']] for f in r['archivos'] if f.get('uso') in ('si', 'ref') and f['code'])
                 for r in (a, b)], K.VERSION, K.INFORME]

    def pares(self, a, b):
        fa, fb = self._usa(a), self._usa(b)
        return [c for c in K.CODIGOS if c in fa and c in fb]

    def comparar(self, ida, idb, esperar=False):
        a, b = self.leer(ida), self.leer(idb)
        if ida == idb:
            raise ValueError('Elija dos rondas distintas.')
        if not self.pares(a, b):
            raise ValueError('No hay ningún MdC que esté en las dos rondas. Revise qué MdC es cada archivo.')
        with self.lock:
            if self.tarea['corriendo']:
                raise ValueError('Ya hay una comparación en curso.')
            self.tarea = {'corriendo': True, 'pct': 1, 'msg': 'Preparando…', 'error': None, 'a': ida, 'b': idb}
        h = threading.Thread(target=metricas.tarea('Comparativa de rondas', self._correr), args=(a, b), daemon=True)
        h.start()
        if esperar:
            h.join()

    def _correr(self, a, b):
        t = self.tarea
        try:
            self._comparar(a, b)
            t.update(pct=100, msg='Listo')
        except Exception as e:                            # noqa: BLE001 (se muestra en la pantalla)
            import traceback
            traceback.print_exc()
            t['error'] = f'No se pudo comparar: {e}'
        finally:
            t['corriendo'] = False

    def _libro(self, f):
        return os.path.join(self.cache, f'{f["md5"]}.v{K.VERSION}.pkl')

    def _comparar(self, a, b):
        t = self.tarea
        os.makedirs(self.cache, exist_ok=True)
        ua, ub = self._usa(a), self._usa(b)
        codes = self.pares(a, b)
        refs = [f for f in b['archivos'] if f.get('uso') == 'ref' and f['tipo'] == 'mdc' and f['code']]
        leer = {}                                         # md5 -> (ruta, caché)
        for r, fs in ((a, [ua[c] for c in codes] + ([ua['ANEXO']] if 'ANEXO' in ua else [])),
                      (b, [ub[c] for c in codes] + refs + ([ub['ANEXO']] if 'ANEXO' in ub else []))):
            for f in fs:
                leer[f['md5']] = (os.path.join(self._dir(r['id']), f['archivo']), self._libro(f))
        par = {c: os.path.join(self.cache, f'{ua[c]["md5"]}-{ub[c]["md5"]}.v{K.VERSION}.pkl') for c in codes}
        faltan = [x for x in leer.values() if not os.path.exists(x[1])]
        pend = [(self._libro(ua[c]), self._libro(ub[c]), par[c]) for c in codes if not os.path.exists(par[c])]

        def avance(que, total, desde, hasta):
            hecho = [0]
            t.update(pct=desde, msg=f'{que}: 0 de {total}')

            def listo(_t):
                hecho[0] += 1
                t.update(pct=round(desde + (hasta - desde) * hecho[0] / total), msg=f'{que}: {hecho[0]} de {total}')
            return listo
        if faltan:
            Workspace._en_procesos(self, K.leer_libro, faltan, avance('Leyendo los libros', len(faltan), 3, 80))
        if pend:
            Workspace._en_procesos(self, K.comparar_par, pend, avance('Buscando diferencias', len(pend), 82, 94))
        t.update(pct=95, msg='Buscando el porqué de cada cambio…')
        an = K.Analisis({c: cachepk.leer(par[c]) for c in codes},
                        {_etiqueta_ref(f): K.recorte(self._libro(f)) for f in refs},
                        tuple(K.recorte(self._libro(u['ANEXO'])) if 'ANEXO' in u else None for u in (ua, ub)),
                        ({c: ua[c]['nombre'] for c in codes}, {c: ub[c]['nombre'] for c in codes}), (titulo(a), titulo(b)))
        r = an.correr()
        r.update(a=a['id'], b=b['id'], fecha=now_iso(), firma=self._firma(a, b),
                 solo_a=[NOMBRE[c] for c in ua if c not in ub], solo_b=[NOMBRE[c] for c in ub if c not in ua],
                 referencias=[f['nombre'] for f in refs])
        d = self._dir_informe(a['id'], b['id'])
        os.makedirs(d, exist_ok=True)
        self._json(os.path.join(d, 'celdas.json'), an.celdas())
        self._json(os.path.join(d, 'informe.json'), r)
        self._podar()

    def _podar(self):
        fs = [os.path.join(self.cache, f) for f in os.listdir(self.cache)]
        for f in sorted(fs, key=os.path.getmtime)[:-CACHE_MAX]:
            try:
                os.remove(f)
            except OSError:
                pass

    # ------------------------------------------------------------------ informe y notas
    def _leer_informe(self, a, b, que, vacio=None):
        try:
            with open(os.path.join(self._dir_informe(a, b), que), encoding='utf-8') as fh:
                return json.load(fh)
        except FileNotFoundError:
            return vacio

    def informe(self, a, b):
        """Informe con las notas del usuario aplicadas: una nota que aclara convierte el ▲ en ✓."""
        r = self._leer_informe(a, b, 'informe.json')
        if not r:
            return None
        ra, rb = self.leer(a), self.leer(b)
        notas = self._leer_informe(a, b, 'notas.json', {})
        for c in r['cambios']:
            n = notas.get(c['id'])
            c['nota'] = n
            c['aclarado'] = bool(n and n.get('aclara') and c['estado'] == 'alerta')
            if c['aclarado']:
                c['estado'] = 'ok'
        self._aclarar(r.get('ediciones'), notas)
        r['rondas'] = [titulo(ra), titulo(rb)]
        r['n_ok'] = sum(c['estado'] == 'ok' for c in r['cambios'])
        r['n_alerta'] = len(r['cambios']) - r['n_ok']
        listos = {c['id'] for c in r['cambios'] if c['aclarado']}
        r['titulares']['revisar'] = [x for x in r['titulares']['revisar'] if x['id'] not in listos]
        r['desactualizado'] = self._firma(ra, rb) != r.pop('firma', None)
        return r

    @staticmethod
    def _aclarar(e, notas):
        """Notas sobre «Qué se editó»: de una fila, o de un grupo (aclara esa razón en todas sus filas)."""
        if not e:
            return
        for t, gs in e['grupos'].items():
            listos = set()
            for g in gs:
                g['nota'] = n = notas.get(g['id'])
                g['aclarado'] = bool(n and n.get('aclara') and g['estado'] == 'alerta')
                if g['aclarado']:
                    g['estado'] = 'ok'
                    listos.add(g['texto'])
            for d in e[t]:
                d['nota'] = n = notas.get(d['id'])
                d['aclarado'] = d['estado'] == 'alerta' and (bool(n and n.get('aclara')) or all(x['grupo'] in listos for x in d['alertas']))
                if d['aclarado']:
                    d['estado'] = 'ok'
        e['n_alerta'] = sum(d['estado'] == 'alerta' for t in e['grupos'] for d in e[t])

    def anotar(self, a, b, cid, texto, aclara, quien=None):
        with self.lock:
            r = self._leer_informe(a, b, 'informe.json')
            e = (r or {}).get('ediciones') or {'grupos': {}}
            ids = {c['id'] for c in (r or {}).get('cambios', [])} | {x['id'] for t, gs in e['grupos'].items() for x in gs + e[t]}
            if cid not in ids:
                raise ValueError('Ese cambio no está en la comparación')
            notas = self._leer_informe(a, b, 'notas.json', {})
            texto = str(texto or '').strip()[:1000]
            if texto:
                notas[cid] = {'texto': texto, 'aclara': bool(aclara), 'quien': quien, 'fecha': now_iso()}
            else:
                notas.pop(cid, None)
            self._json(os.path.join(self._dir_informe(a, b), 'notas.json'), notas)

    def celdas(self, a, b, cid, code):
        d = (self._leer_informe(a, b, 'celdas.json', {}) or {}).get(cid) or {}
        return d.get(code) or {'n': 0, 'filas': []}

    def excel(self, a, b):
        from .rondas_excel import informe_xlsx
        r = self.informe(a, b)
        if not r:
            raise ValueError('Primero compare las dos rondas.')
        p = os.path.join(self._dir_informe(a, b), 'informe.xlsx')
        tmp = f'{p}.{uuid.uuid4().hex[:6]}.tmp'
        with open(tmp, 'wb') as fh:
            fh.write(informe_xlsx(r))
        os.replace(tmp, p)
        limpio = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', f'Comparativa {r["rondas"][0]} vs {r["rondas"][1]}')[:120]
        return p, limpio + '.xlsx'


# ====================================================================== API (se monta en server.py)
router = APIRouter(prefix='/api/rondas')
_unica = {}


def _rondas():
    from . import server                                  # import tardío: server importa este módulo
    raiz = str(server.CATALOGO.root)
    if raiz not in _unica:
        _unica[raiz] = Rondas(raiz)
    return _unica[raiz]


async def _en_hilo(fn, *a):
    try:
        return await run_in_threadpool(fn, *a)
    except ValueError as e:
        raise HTTPException(400, str(e))
    except OSError as e:
        raise HTTPException(500, f'No se pudo guardar en la carpeta de trabajo: {e}')


def _ficha_ronda(r):
    return {**r, 'titulo': titulo(r), 'n_mdc': sum(f['tipo'] == 'mdc' and f['uso'] == 'si' for f in r['archivos'])}


@router.get('')
def rondas_estado():
    R = _rondas()
    rs = {r['id']: r for r in R.listar()}
    inf = []
    if os.path.isdir(R.informes):
        for x in os.listdir(R.informes):
            a, _, b = x.partition('__')
            p = os.path.join(R.informes, x, 'informe.json')
            if a in rs and b in rs and os.path.isfile(p):
                inf.append({'a': a, 'b': b, 'fecha': datetime.datetime.fromtimestamp(os.path.getmtime(p)).isoformat(timespec='seconds')})
    return {'rondas': [_ficha_ronda(r) for r in rs.values()], 'informes': sorted(inf, key=lambda x: x['fecha'], reverse=True),
            'tarea': R.tarea, 'codigos': NOMBRE}


@router.post('/subir')
async def rondas_subir(files: list[UploadFile] = File(...), rutas: str = Form('[]'), numero: str = Form(''), nombre: str = Form('')):
    """Un .zip o los archivos de una carpeta (rutas: lista JSON con la ruta relativa de cada uno)."""
    try:
        rel = [_nfc(str(x)) for x in json.loads(rutas or '[]')]
    except (ValueError, TypeError):
        rel = []

    def guardar():
        R = _rondas()
        zips = [f for f in files if (f.filename or '').lower().endswith('.zip')]
        if zips and len(files) > 1:
            raise ValueError('Suba un solo .zip por ronda, o bien la carpeta.')
        if zips:
            return R.desde_zip(zips[0].file, numero, nombre, _nfc(zips[0].filename))

        def copia(f):
            def escribir(p):
                with open(p, 'wb') as dst:
                    shutil.copyfileobj(f.file, dst, 1 << 20)
            return escribir
        ent = [((rel[i] if i < len(rel) and rel[i] else _nfc(f.filename)).replace('\\', '/'), copia(f)) for i, f in enumerate(files)]
        return R.crear(ent, numero, nombre, ent[0][0].split('/')[0] if '/' in ent[0][0] else f'{len(ent)} archivos')
    return _ficha_ronda(await _en_hilo(guardar))


@router.post('/proyecto')
async def rondas_proyecto(req: Request):
    """Los MdC (y el Anexo) del proyecto abierto, tal como se subieron, como una ronda más."""
    from . import server
    b, w = await req.json(), server.ws()

    def guardar():
        d = w.orig_dir
        fs = [f for f in sorted(os.listdir(d)) if _interesa(f) and os.path.isfile(os.path.join(d, f))]
        return _rondas().crear([(_nfc(f), lambda p, f=f: copiar_liviano(os.path.join(d, f), p)) for f in fs],
                               b.get('numero'), b.get('nombre'), 'MdC del proyecto')
    return _ficha_ronda(await _en_hilo(guardar))


@router.post('/editar/{rid}')
async def rondas_editar(rid: str, req: Request):
    return _ficha_ronda(await _en_hilo(_rondas().editar, rid, await req.json()))


@router.post('/eliminar/{rid}')
async def rondas_eliminar(rid: str):
    await _en_hilo(_rondas().eliminar, rid)
    return {'ok': True}


@router.post('/comparar')
async def rondas_comparar(req: Request):
    b = await req.json()
    await _en_hilo(_rondas().comparar, b.get('a'), b.get('b'))
    return {'ok': True}


@router.get('/tarea')
def rondas_tarea():
    return _rondas().tarea


@router.get('/informe')
async def rondas_informe(a: str, b: str):
    return {'informe': await _en_hilo(_rondas().informe, a, b)}


@router.get('/celdas')
async def rondas_celdas(a: str, b: str, id: str, mdc: str):
    return await _en_hilo(_rondas().celdas, a, b, id, mdc)


@router.post('/nota')
async def rondas_nota(req: Request):
    from .acceso import USUARIO
    b = await req.json()
    await _en_hilo(_rondas().anotar, b.get('a'), b.get('b'), b.get('id'), b.get('texto'), b.get('aclara'), USUARIO.get())
    return {'ok': True}


@router.get('/excel')
async def rondas_excel(a: str, b: str):
    p, nombre = await _en_hilo(_rondas().excel, a, b)
    return FileResponse(p, filename=nombre, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
