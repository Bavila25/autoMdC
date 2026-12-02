"""El "libro" en MdC Studio: las herramientas CLI (revisar_libro, propagar_cambios, generar_anexo7,
trazabilidad) expuestas a la app. La lógica no se reescribe: se importa de herramientas/.

- Una tarea a la vez, en segundo plano, con bitácora que la interfaz consulta.
- Fuente de los MdC: los originales (lo que subió el usuario) o una versión guardada y recalculada.
- Resultados: JSON en workspace/libro/ y reportes xlsx en workspace/salida/<tarea>_<fecha>/.
- Propagar desde el maestro (IND) no escribe archivos: registra los cambios en el registro de la app,
  donde se pueden revisar, deshacer, guardar como versión y recalcular.
"""
import collections
import datetime
import json
import os
import re
import sys
import threading
import traceback

from .model import canon, is_formula, now_iso

HERE = os.path.dirname(os.path.abspath(__file__))
HERR = os.path.abspath(os.path.join(HERE, '..', '..'))
if HERR not in sys.path:
    sys.path.insert(0, HERR)

import revisar_libro as RL      # noqa: E402
import propagar_cambios as PC   # noqa: E402
import generar_anexo7 as GA     # noqa: E402
import trazabilidad as TZ       # noqa: E402

CODIGOS = list(RL.MDC)          # IND, BLQ, B12, B13, B23, T123
MAESTRO = 'IND'
HOJAS_NO_PROPAGAR = re.compile(r'^0\d_')
HOJAS_TRABAJO = {'Hoja1', 'Hoja2', 'Hoja3'}


def _ts():
    return datetime.datetime.now().strftime('%Y%m%d_%H%M%S')


def _js(v):
    """Valor de celda apto para JSON."""
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    return str(v)


def impacto_vinculo(hoja, celda):
    """¿Una celda que lee de otro MdC mueve precios? Según lo verificado en ESTADO §2."""
    col = re.sub(r'\d', '', celda)
    fila = int(re.sub(r'\D', '', celda) or 0)
    if hoja == 'Dimensionamiento' and 3 <= fila <= 79 and col in ('M', 'N', 'Q', 'R'):
        return 'no', 'Tasa actual: solo alimenta «Análisis de Tasas», que nadie referencia'
    if HOJAS_NO_PROPAGAR.match(hoja) or hoja in HOJAS_TRABAJO:
        return 'no', 'hoja del Anexo o de trabajo: ninguna hoja del motor la referencia (verificado 02-12)'
    if hoja == 'PARAMETERS' and fila == 229:
        return 'sí', 'IPC: el aumento salarial anual pasa a C229:E229 y de ahí a todos los costos'
    return 'revisar', 'sin verificar: seguir la cadena en el MdC'


class Libro:
    def __init__(self, ws):
        self.ws = ws
        self.dir = os.path.join(ws.root, 'libro')
        os.makedirs(self.dir, exist_ok=True)
        self.base_pkl = os.path.join(self.dir, f'linea_base_{MAESTRO}.pkl')
        self.lock = threading.Lock()
        self.job = {'tipo': None, 'running': False, 'msg': '', 'log': [], 'error': None, 'inicio': None, 'fin': None}
        self._propagacion = None   # último resultado de detectar (con ediciones), en memoria

    # ------------------------------------------------------------------ persistencia de resultados
    def _p(self, name):
        return os.path.join(self.dir, name + '.json')

    def guardar(self, name, data):
        tmp = self._p(name) + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(data, fh, ensure_ascii=False, default=str)
        os.replace(tmp, self._p(name))

    def cargar(self, name):
        try:
            with open(self._p(name), encoding='utf-8') as fh:
                return json.load(fh)
        except (FileNotFoundError, json.JSONDecodeError):
            return None

    # ------------------------------------------------------------------ fuentes de MdC
    def fuentes(self):
        """Originales y versiones guardadas con los 6 MdC recalculados."""
        ws = self.ws
        orig = {m['code']: m['path'] for m in ws.mdcs if m['code'] in CODIGOS}
        out = [{'id': 'originales', 'titulo': 'Originales (los xlsx subidos)',
                'faltan': [c for c in CODIGOS if c not in orig], 'nota': 'Valores guardados por Excel.'}]
        for v in reversed(ws.versions):
            rec = v.get('recalc') or {}
            faltan = [c for c in CODIGOS if c not in rec]
            out.append({'id': v['id'], 'titulo': f'Versión {v["id"]}' + (f' · {v["note"]}' if v.get('note') else ''),
                        'faltan': faltan,
                        'nota': 'Recalculada con LibreOffice.' if not faltan else 'Sin recalcular: primero «Recalcular».'})
        return out

    def archivos(self, fuente='originales'):
        ws = self.ws
        if not fuente or fuente == 'originales':
            files = {m['code']: m['path'] for m in ws.mdcs if m['code'] in CODIGOS}
        else:
            v = next((x for x in ws.versions if x['id'] == fuente), None)
            if v is None:
                raise ValueError(f'No existe la versión {fuente}')
            files = dict(v.get('recalc') or {})
        faltan = [c for c in CODIGOS if c not in files or not os.path.exists(files[c])]
        if faltan:
            raise ValueError('Faltan MdC en la fuente: ' + ', '.join(faltan) +
                             ('. Súbalos en la vista Archivos.' if fuente in (None, 'originales')
                              else '. Recalcule la versión antes de usarla.'))
        return {c: files[c] for c in CODIGOS}

    # ------------------------------------------------------------------ tareas en segundo plano
    def estado(self):
        j = dict(self.job)
        j['log'] = j['log'][-40:]
        return j

    def lanzar(self, tipo, fn, *args):
        with self.lock:
            if self.job['running']:
                raise RuntimeError(f'Ya hay una tarea en curso ({self.job["tipo"]}). Espere a que termine.')
            if self.ws.index_job.running or self.ws.recalc_job.running:
                raise RuntimeError('Hay un indexado o recálculo en curso; espere a que termine.')
            self.job = {'tipo': tipo, 'running': True, 'msg': 'Iniciando…', 'log': [], 'error': None,
                        'inicio': now_iso(), 'fin': None}
        threading.Thread(target=self._run, args=(fn, args), daemon=True).start()

    def _log(self, m):
        m = str(m).strip()
        if m:
            self.job['log'].append(m)
            self.job['msg'] = m

    def _run(self, fn, args):
        try:
            fn(*args)
            self.job['msg'] = 'Listo'
        except Exception as e:  # el error se muestra en la interfaz
            traceback.print_exc()
            self.job['error'] = str(e)
            self.job['msg'] = 'Error'
        finally:
            self.job['running'] = False
            self.job['fin'] = now_iso()

    # ================================================================== 1. revisión del libro
    def revisar(self, fuente):
        self.lanzar('revision', self._revisar, fuente)

    def _revisar(self, fuente):
        files = self.archivos(fuente)
        res = RL.analizar(files, log=self._log)
        outdir = os.path.join(self.ws.out_dir, f'libro_{_ts()}')
        os.makedirs(outdir, exist_ok=True)
        rep = os.path.join(outdir, 'revision_libro.xlsx')
        RL.escribir_reporte(res, rep)
        actuales = {os.path.basename(f): c for c, f in files.items()}
        cab_p = ['mdc', 'margen', 'horas', 'ipc_L', 'ipc_M', 'ipc_N', 'ipc_O', 'ipc_P', 'ipc_Q', 'ia', 'ipc_vinculado']
        data = {
            'fecha': now_iso(), 'fuente': fuente or 'originales', 'reporte': rep,
            'archivos': {c: os.path.basename(f) for c, f in files.items()},
            'parametros': [dict(zip(cab_p, [_js(x) for x in r])) for r in res['param_rows']],
            'atipicos': sorted(res['atipicos'], key=lambda x: (x[0], x[1], x[2], x[3])),
            'escenario': sorted(res['escenario'], key=lambda x: (x[0], x[1], x[2])),
            'resumen_atipicos': [[h, m, t, n] for (h, m, t), n in res['agrup'].most_common()],
            'resumen_escenario': [[h, m, t, n] for (h, m, t), n in res['agrup_e'].most_common()],
            'vinculos': [x[:6] for x in res['vin']],
            'vinculos_alerta': [x[:6] for x in res['vin_alerta']],
            'grafo': self._grafo(res, actuales),
        }
        self.guardar('revision', data)
        self._log(f'Revisión lista: {len(data["atipicos"])} atípicos, {len(data["escenario"])} filas de escenario, '
                  f'{len(data["vinculos_alerta"])} vínculos rotos/otra versión')

    @staticmethod
    def _grafo(res, actuales):
        """Aristas «MdC lee de otro libro» agrupadas por hoja, con su impacto en precios."""
        aristas = collections.OrderedDict()
        for c in RL.MDC:
            V, usos = res['V'][c], res['USOS'][c]
            for n, dest in V.items():
                celdas = usos.get(n, [])
                if not celdas:
                    continue
                nombre = RL.nombre_archivo(dest)
                clase = RL.clasificar(dest, set(actuales))
                hacia = actuales.get(nombre)
                for cel in celdas:
                    hoja, a = cel.split('!')
                    imp, motivo = impacto_vinculo(hoja, a)
                    k = (c, hacia or nombre, hoja, imp)
                    e = aristas.setdefault(k, {'desde': c, 'hacia': hacia, 'archivo': nombre, 'clase': clase,
                                               'hoja': hoja, 'impacto': imp, 'motivo': motivo, 'celdas': []})
                    e['celdas'].append(a)
        lista = list(aristas.values())
        for e in lista:
            e['n'] = len(e['celdas'])
            e['rango'] = _rango(e['celdas'])
        # lectura para el usuario: ¿qué pasa si edito el maestro?
        siguen = sorted({e['desde'] for e in lista if e['hacia'] == MAESTRO and e['impacto'] != 'no'})
        sin_vinculo = [c for c in RL.MDC if c != MAESTRO and c not in siguen]
        return {'aristas': lista, 'maestro': MAESTRO, 'siguen_por_vinculo': siguen, 'sin_vinculo': sin_vinculo}

    # ================================================================== 1b. propagación desde el maestro
    def base_info(self):
        if not os.path.exists(self.base_pkl):
            return None
        b = PC.cargar_base(self.base_pkl)
        return {'archivo': b['archivo'], 'fecha': b['fecha'],
                'celdas': sum(len(x) for x in b['celdas'].values())}

    def candidatos_base(self):
        """Archivos del maestro que pueden servir de línea base: el actual y los retirados."""
        ws = self.ws
        out = []
        m = next((x for x in ws.mdcs if x['code'] == MAESTRO), None)
        if m:
            out.append({'ruta': 'actual', 'titulo': f'IND actual · {m["file"]}'})
        ret = os.path.join(ws.orig_dir, '_retirados')
        if os.path.isdir(ret):
            for lote in sorted(os.listdir(ret), reverse=True):
                d = os.path.join(ret, lote)
                if not os.path.isdir(d):
                    continue
                for f in sorted(os.listdir(d)):
                    if 'independiente' in f.lower() and f.lower().endswith(('.xlsx', '.xlsm')):
                        out.append({'ruta': f'_retirados/{lote}/{f}', 'titulo': f'IND retirado el {lote} · {f}'})
        return out

    def _ruta_base(self, ruta):
        ws = self.ws
        if ruta in (None, '', 'actual'):
            m = next((x for x in ws.mdcs if x['code'] == MAESTRO), None)
            if not m:
                raise ValueError('No hay Independiente en el espacio de trabajo.')
            return m['path']
        validas = {c['ruta'] for c in self.candidatos_base()}
        if ruta not in validas:
            raise ValueError('Línea base no válida.')
        return os.path.join(ws.orig_dir, *ruta.split('/'))

    def fijar_base(self, ruta):
        path = self._ruta_base(ruta)
        self.lanzar('linea_base', self._fijar_base, path)

    def _fijar_base(self, path):
        self._log(f'Leyendo {os.path.basename(path)} como línea base del IND…')
        n = PC.fijar_base(path, self.base_pkl)
        self._propagacion = None
        self._log(f'Línea base guardada: {n} celdas')

    def detectar(self, opciones):
        if not os.path.exists(self.base_pkl):
            raise ValueError('Primero fije la línea base del IND.')
        self.lanzar('propagacion', self._detectar, opciones or {})

    def _detectar(self, op):
        files = self.archivos('originales')
        base = PC.cargar_base(self.base_pkl)
        lista = lambda k: {x.strip() for x in (op.get(k) or '').split(',') if x.strip()} or None
        res = PC.detectar(files, MAESTRO, base, solo=lista('hojas'), excl=lista('excluir_hojas') or set(),
                          destinos=lista('destinos'), log=self._log)
        self._propagacion = res
        por_hoja = collections.Counter(h for h, _ in res['cambios'])
        filas = [[d, h, c, est, _js(a), _js(b), _js(x)] for d, h, c, est, a, b, x in res['filas']]
        data = {'fecha': now_iso(), 'base': self.base_info(), 'origen': os.path.basename(files[MAESTRO]),
                'opciones': op, 'n_cambios': len(res['cambios']), 'por_hoja': por_hoja.most_common(),
                'conteo': {d: dict(c) for d, c in res['conteo'].items()},
                'propagables': {d: sum(len(x) for x in ed.values()) for d, (ed, _c) in res['edits_por'].items()},
                'filas': filas, 'registrado': None}
        self.guardar('propagacion', data)
        self._log(f'{len(res["cambios"])} celdas cambiaron en el IND desde la línea base')

    def registrar_propagacion(self, destinos=None):
        """Lleva las celdas «se propaga» al registro de cambios de la app (una entrada por destino y hoja)."""
        res = self._propagacion
        data = self.cargar('propagacion')
        if res is None or data is None:
            raise ValueError('Primero revise qué se propagaría (la revisión se pierde al reiniciar la app).')
        if data.get('registrado'):
            raise ValueError('Esta propagación ya está en el registro.')
        ws = self.ws
        entradas, omitidas = [], []
        for d, (ed, _c) in res['edits_por'].items():
            if destinos and d not in destinos:
                continue
            if d not in ws.codes:
                continue
            for hoja, celdas in ed.items():
                cambios = []
                for a, v in sorted(celdas.items()):
                    if isinstance(ws.original_content(d, hoja, a), dict):   # fórmula matricial: solo en Excel
                        omitidas.append(f'{d} {hoja}!{a}')
                    else:
                        cambios.append({'code': d, 'addr': a, 'content': v})
                if not cambios:
                    continue
                e = ws.edit(hoja, cambios, label=f'Propagación IND → {d} · {hoja} ({len(cambios)} celdas)')
                if e:
                    entradas.append({'id': e['id'], 'destino': d, 'hoja': hoja, 'celdas': len(e['cells'])})
        data['registrado'] = {'fecha': now_iso(), 'entradas': entradas, 'omitidas': omitidas}
        self.guardar('propagacion', data)
        return data['registrado']

    # ================================================================== 2. Anexo 7
    def anexos(self):
        from . import archivos as AR
        return [a['file'] for a in AR.listar(self.ws)['archivos'] if a['tipo'] == 'anexo']

    def generar_anexo(self, op):
        anexo = op.get('anexo') or (self.anexos() or [None])[0]
        if not anexo or anexo not in self.anexos():
            raise ValueError('Suba el Anexo 7 base en la vista Archivos.')
        if op.get('deflactor') not in (None, 'informar', 'cero'):
            raise ValueError('Opción de deflactor no válida.')
        self.lanzar('anexo', self._generar_anexo, op, os.path.join(self.ws.orig_dir, anexo))

    def _generar_anexo(self, op, anexo):
        files = self.archivos(op.get('fuente'))
        solo = bool(op.get('solo_revisar'))
        salida = None
        if not solo:
            outdir = os.path.join(self.ws.out_dir, f'anexo_{_ts()}')
            os.makedirs(outdir, exist_ok=True)
            stem = os.path.splitext(os.path.basename(anexo))[0]
            salida = os.path.join(outdir, f'{stem}_generado.xlsx')
        try:
            res = GA.generar(files, anexo, salida, op.get('deflactor') or 'informar', log=self._log)
        except GA.ErrorAnexo as e:
            raise ValueError(f'No se generó: {e}')
        data = {'fecha': now_iso(), 'fuente': op.get('fuente') or 'originales', 'anexo_base': os.path.basename(anexo),
                'deflactor': op.get('deflactor') or 'informar', 'solo_revisar': solo,
                'chequeos': res['chequeos'], 'avisos': res['avisos'],
                'cambios': [[_js(x) for x in r] for r in res['log']],
                'negativos': [list(x) for x in res['negativos']],
                'salida': res['salida'], 'registro': res['registro'], 'verificacion': None}
        if salida and op.get('verificar'):
            self._log('Verificando con LibreOffice (recalcula el Anexo generado)…')
            v = GA.verificar_datos(salida)
            data['verificacion'] = ({'disponible': False} if v is None else
                                    {'disponible': True, 'errores': [list(map(_js, x)) for x in v['errores']],
                                     'g_mal': [list(map(_js, x)) for x in v['g_mal']],
                                     'estados': [list(map(_js, x)) for x in v['estados']],
                                     'pendientes': [list(map(_js, x)) for x in v['pendientes']]})
        self.guardar('anexo', data)
        self._log(f'Anexo: {len(data["cambios"])} cambios, {len(data["negativos"])} filas con deflactor negativo')

    # ================================================================== 3. Trazabilidad
    def trazar(self, fuente):
        self.lanzar('trazabilidad', self._trazar, fuente)

    def _trazar(self, fuente):
        files = self.archivos(fuente)
        R, D = [], []
        for cod in TZ.BLOQUE:
            self._log(f'trazando {cod}…')
            r, d = TZ.trazar(cod, files[cod])
            R += r; D += d
        outdir = os.path.join(self.ws.out_dir, f'trazabilidad_{_ts()}')
        os.makedirs(outdir, exist_ok=True)
        rep = os.path.join(outdir, 'trazabilidad.xlsx')
        TZ.escribir_reporte(R, D, rep)
        data = {'fecha': now_iso(), 'fuente': fuente or 'originales', 'reporte': rep,
                'cab_resumen': TZ.RESUMEN_CAB, 'cab_detalle': TZ.DETALLE_CAB,
                'resumen': [[_js(x) for x in r] for r in R], 'detalle': [[_js(x) for x in d] for d in D]}
        self.guardar('trazabilidad', data)
        self._log(f'{len(R)} líneas trazadas · {sum(1 for x in R if x[-1] != "OK")} controles a revisar')

    # ================================================================== aviso de sincronía al editar
    def sincronia(self, sheet, entry):
        """Tras editar el maestro: qué otros MdC tenían esa celda igual (en sincronía) y no se editaron.
        Devuelve [{addr, contenido, codes}] para ofrecer «propagar también a…»."""
        ws = self.ws
        if not entry or HOJAS_NO_PROPAGAR.match(sheet) or sheet in HOJAS_TRABAJO:
            return []
        editados = collections.defaultdict(set)
        for c in entry['cells']:
            editados[c['addr']].add(c['code'])
        present = set(ws.meta.get(sheet, {}).get('present', []))
        out = []
        for c in entry['cells']:
            if c['code'] != MAESTRO:
                continue
            before, after = c['before'], c['after']
            if isinstance(after, str) and re.search(r'\[\d+\]', after):
                continue    # fórmula con vínculo externo: el índice [n] cambia entre libros
            codes = []
            for d in ws.codes:
                if d == MAESTRO or d in editados[c['addr']] or d not in present:
                    continue
                cur = ws.overlay.get((d, sheet, c['addr']))
                actual = cur[0] if cur else ws.original_content(d, sheet, c['addr'])
                if canon(actual) == canon(before) and is_formula(actual) == is_formula(before):
                    codes.append(d)
            if codes:
                out.append({'addr': c['addr'], 'contenido': after, 'codes': codes})
        return out


def _rango(celdas):
    """Resumen corto de una lista de celdas: 'Q3:Q24 (17)' o 'L229, M229'."""
    if len(celdas) <= 3:
        return ', '.join(celdas)
    cols = {re.sub(r'\d', '', c) for c in celdas}
    filas = sorted(int(re.sub(r'\D', '', c)) for c in celdas)
    if len(cols) == 1:
        col = cols.pop()
        return f'{col}{filas[0]}:{col}{filas[-1]} ({len(celdas)} celdas)'
    return f'{celdas[0]} … {celdas[-1]} ({len(celdas)} celdas)'
