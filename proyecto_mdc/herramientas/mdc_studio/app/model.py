"""Modelo de trabajo de MdC Studio.

- Descubre los MdC en workspace/originales (los originales nunca se modifican).
- Indexa todas las hojas de todos los MdC (contenido + valor) con caché en disco.
- Une las hojas "celda a celda" para los N MdC y detecta diferencias.
- Mantiene un registro (journal) de cambios que se superpone a los originales.
- Guarda versiones (xlsx editados quirúrgicamente) y opcionalmente las recalcula con LibreOffice.
"""
import csv
import datetime
import hashlib
import io
import json
import os
import pickle
import re
import shutil
import subprocess
import tempfile
import threading
import time
import uuid
from collections import OrderedDict

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

from . import metricas
from . import cachepk, procesos, xlsx_io
from .vinculos import mismo_vinculo, preparar as preparar_vinculos
from .xlsx_io import is_formula, split_addr

KNOWN = [  # patrón en nombre de archivo -> código, nombre, color
    (r'independiente1', 'IND_1', 'Independiente (_1, Ver1.0)', '#2563eb'),
    (r'independiente', 'IND', 'Independiente (maestro)', '#0891b2'),
    (r'bloques', 'BLQ', 'Bloques M01·M02·M03', '#7c3aed'),
    (r'endusercanales', 'B12', 'End User + Canales', '#db2777'),
    (r'enduserinfra', 'B13', 'End User + Infra', '#ea580c'),
    (r'canalesinfra', 'B23', 'Canales + Infra', '#16a34a'),
    (r'integra', 'T123', 'Integral', '#475569'),
]
FALLBACK_COLORS = ['#0d9488', '#b45309', '#9333ea', '#be123c', '#4d7c0f', '#1d4ed8']



def norm_nombre(nombre):
    """Nombre de archivo para reconocer el escenario: sin tildes, en minúsculas y solo letras y números.
    «Combinación_EndUser+Canales» → «combinacionendusercanales»."""
    import unicodedata
    t = unicodedata.normalize('NFKD', str(nombre))
    t = ''.join(ch for ch in t if not unicodedata.combining(ch))
    return re.sub(r'[^a-z0-9]', '', t.lower())


def now_iso():
    return datetime.datetime.now().isoformat(timespec='seconds')


def md5(path):
    h = hashlib.md5()
    with open(path, 'rb') as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


_VINCULO = re.compile(r'\[\d+\]')


def canon(v):
    """Forma canónica para comparar contenidos entre MdC."""
    if isinstance(v, str):
        if not v.startswith('='):
            return v
        v2 = (_VINCULO.sub('', v) if '[' in v else v).replace("'", '')
        c = v2[1:].lstrip()[:1]
        if c and (c.isdigit() or c in '+-.iInN'):     # solo lo que float() podría aceptar («=5», «=-1,2»…)
            try:
                return float(v2[1:])
            except ValueError:
                pass
        return v2
    if isinstance(v, dict):
        return ('ARR', v.get('array'))
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    return v


def igual(a, b):
    """Mismo contenido dentro de UN MdC. canon() ignora el número de los vínculos ([22] es otro archivo en cada libro);
    en el mismo libro, [22] y [25] sí son archivos distintos."""
    return canon(a) == canon(b) and mismo_vinculo(a, b)


META_VERSION = 1          # subir si cambia lo que calcula _build_meta (invalida su caché en disco)


NOTAS_AUTO = ('Recálculo automático', 'Recálculo para descargar')   # versiones que crea la app sola
MAX_VERSIONES_AUTO = 5    # de esas se conservan las últimas N (las guardadas a mano, siempre)
TOPE_LECTURA, TOPE_GRAFOS = 6, 3   # procesos a la vez: leer un MdC usa ≈ 170 MB; su grafo, ≈ 1 GB


def _hilos_indexado(n, tope=TOPE_LECTURA):
    """Procesos en paralelo: la mitad de los núcleos hasta el tope (cuidando la RAM). MDC_WORKERS lo fija a mano
    (1 = de a uno, sin procesos aparte)."""
    try:
        w = int(os.environ.get('MDC_WORKERS', '0'))
    except ValueError:
        w = 0
    if w <= 0:
        w = min(tope, max(1, (os.cpu_count() or 2) // 2))
    return max(1, min(w, n))


def _tam_carpeta(d):
    n = 0
    for raiz, _ds, fs in os.walk(xlsx_io.ruta_larga(d)):
        for f in fs:
            try:
                n += os.path.getsize(os.path.join(raiz, f))
            except OSError:
                pass
    return n


def copiar_liviano(src, dst):
    """dst igual a src sin gastar disco: enlace duro (mismo volumen) o, si no se puede, copia. Seguro porque la app
    nunca reescribe un libro en su lugar (siempre escribe uno nuevo y lo cambia con os.replace)."""
    src, dst = xlsx_io.ruta_larga(src), xlsx_io.ruta_larga(dst)
    if os.path.exists(dst):
        os.remove(dst)
    try:
        os.link(src, dst)
    except OSError:
        shutil.copy2(src, dst)


def _guardar_pickle(obj, ruta):
    cachepk.guardar(obj, ruta)                          # comprimido (≈ 1/6 del tamaño)


def indexar_libro(path, carpeta):
    """Lee un MdC y deja en carpeta (la de su hash) una caché por hoja y el índice (el índice va al final: marca
    que terminó). Corre en un proceso aparte para leer varios MdC a la vez."""
    data = xlsx_io.read_workbook(path)
    paths = xlsx_io.sheet_xml_paths(path)
    index = OrderedDict()
    for n, (s, d) in enumerate(data.items()):
        try:
            widths = xlsx_io.column_widths(path, paths[s])
        except Exception:
            widths = {}
        index[s] = {'n': n, 'max_row': d['max_row'], 'max_col': d['max_col'],
                    'state': d['state'], 'widths': widths}
        _guardar_pickle(d['cells'], os.path.join(carpeta, 'h%03d.pkl' % n))
    _guardar_pickle(index, os.path.join(carpeta, 'indice.pkl'))


def grafo_libro(carpeta):
    """Arma y guarda el grafo de dependencias de un MdC ya indexado (proceso aparte; ≈ 20 s por MdC)."""
    from .dependencias import construir
    cp = os.path.join(carpeta, 'dependencias.pkl')
    if os.path.exists(cp):
        return
    index = cachepk.leer(os.path.join(carpeta, 'indice.pkl'))

    def hojas():
        for s, e in index.items():
            yield s, cachepk.leer(os.path.join(carpeta, 'h%03d.pkl' % e['n']))
    _guardar_pickle(construir(hojas()), cp)


def parse_input(text):
    """Texto escrito por el usuario -> contenido de celda."""
    if text is None:
        return None
    if not isinstance(text, str):
        return text
    t = text.strip()
    if t == '':
        return None
    if t.startswith('='):
        return t
    if t.upper() in ('VERDADERO', 'TRUE'):
        return True
    if t.upper() in ('FALSO', 'FALSE'):
        return False
    pct = t.endswith('%')
    s = t[:-1].strip() if pct else t
    s2 = s.replace(' ', '')
    if re.fullmatch(r'-?\d{1,3}(\.\d{3})+(,\d+)?', s2):      # 1.234.567,89
        s2 = s2.replace('.', '').replace(',', '.')
    elif re.fullmatch(r'-?\d+,\d+', s2):                       # 0,15
        s2 = s2.replace(',', '.')
    elif re.fullmatch(r'-?\d{1,3}(,\d{3})+(\.\d+)?', s2):      # 1,234,567.89
        s2 = s2.replace(',', '')
    try:
        n = float(s2)
        if pct:
            n /= 100
        return int(n) if n.is_integer() and not pct and '.' not in s2 else n
    except ValueError:
        return text


class Job:
    def __init__(self, name):
        self.name, self.done, self.total, self.msg, self.running, self.error = name, 0, 0, '', False, None
        self.items = {}          # recálculo: código -> {estado, esperado, ini, seg}
        self.t0, self.fase, self.motor, self.workers = None, '', '', 1
        self.cancelar, self.procs, self.firma = False, [], None

    def progreso(self):
        """(porcentaje 0-100, segundos restantes estimados) a partir de lo que tardó cada MdC antes."""
        if not self.items:
            return (100 * self.done / self.total if self.total else 0), None
        now, parte, rest_run, rest_cola = time.time(), 0.0, [], 0.0
        for it in self.items.values():
            esp = max(it.get('esperado') or 120, 5)
            if it['estado'] in ('listo', 'error'):
                parte += 1
            elif it['estado'] == 'calculando':
                t = now - it['ini']
                parte += min(t / esp, .97) * .9
                rest_run.append(max(esp - t, 3))
            elif it['estado'] == 'leyendo':
                parte += .93
                rest_run.append(5)
            else:
                rest_cola += esp
        pct = 95 * parte / len(self.items)
        if self.fase == 'comparando':
            pct = 97
        eta = max(max(rest_run, default=0), (sum(rest_run) + rest_cola) / max(self.workers, 1)) + (8 if self.fase != 'comparando' else 4)
        return round(pct, 1), round(eta)

    def as_dict(self):
        pct, eta = self.progreso() if self.running else (100 if self.total else 0, None)
        return {'name': self.name, 'done': self.done, 'total': self.total, 'msg': self.msg,
                'running': self.running, 'error': self.error, 'pct': pct, 'eta': eta, 'fase': self.fase,
                'cancelado': bool(self.cancelar and not self.running),
                'motor': self.motor, 'workers': self.workers,
                'transcurrido': round(time.time() - self.t0) if self.t0 and self.running else None,
                'items': [{'code': c, 'estado': it['estado'],
                           'seg': it.get('seg') or (round(time.time() - it['ini']) if it.get('ini') else None),
                           'esperado': round(it.get('esperado') or 0)} for c, it in self.items.items()]}


class Workspace:
    def __init__(self, root):
        self.root = os.path.abspath(root)
        self.orig_dir = os.path.join(self.root, 'originales')
        self.out_dir = os.path.join(self.root, 'salida')
        self.cache_dir = os.path.join(self.root, '.cache')
        for d in (self.orig_dir, self.out_dir, self.cache_dir):
            os.makedirs(d, exist_ok=True)
        self.lock = threading.RLock()
        self._guardando = threading.Lock()    # una «Guardar versión» a la vez (sin frenar las ediciones)
        self.index_job = Job('indexado')
        self.recalc_job = Job('recalculo')
        self.mdcs, self.others = [], []
        self.meta = {}           # hoja -> metadatos
        self.base_diff = {}      # hoja -> set(addr) con diferencias en los originales
        self.matrix = {}         # (a,b) -> n celdas distintas
        self._unified = OrderedDict()
        self._raw_mem = OrderedDict()
        self._mem_lock = threading.Lock()     # el LRU de hojas: varios hilos leen hojas a la vez (precarga, vistas)
        self._grafo = None
        self._grafos_armando = False   # True mientras otros procesos arman los grafos de dependencias
        self._inertes = set()      # (code, hoja, celda, entrada): ediciones de las que no depende ninguna fórmula
        self._chequeadas = set()    # ya clasificadas (inertes o no)
        self.journal = self._load_json('journal.json', [])
        if any(c['code'] == 'IND_MG25' for e in self.journal for c in e['cells']):
            for e in self.journal:
                for c in e['cells']:
                    if c['code'] == 'IND_MG25':
                        c['code'] = 'IND'
            self._save_json('journal.json', self.journal)
        self.versions = self._load_json('versiones.json', [])
        self._rebuild_overlay()
        self.discover()

    # ------------------------------------------------------------------ persistencia
    def _p(self, name):
        return os.path.join(self.root, name)

    def _load_json(self, name, default):
        try:
            with open(self._p(name), encoding='utf-8') as fh:
                return json.load(fh)
        except (FileNotFoundError, json.JSONDecodeError):
            return default

    def _save_json(self, name, data):
        tmp = self._p(name + '.tmp')
        # el registro y las versiones crecen a cientos de KB y se escriben en cada edición: compactos, que json los
        # escribe ~3 veces más rápido (con sangría no usa su versión en C)
        grande = name in ('journal.json', 'versiones.json')
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(data, fh, ensure_ascii=False, indent=None if grande else 1,
                      separators=(',', ':') if grande else None)
        os.replace(tmp, self._p(name))

    # ------------------------------------------------------------------ descubrimiento
    def discover(self):
        cfg = {m['file']: m for m in self._load_json('mdcs.json', [])}
        for m in cfg.values():   # el Independiente se llama IND (antes IND_MG25 para la versión Mg25)
            if m.get('code') == 'IND_MG25':
                m['code'], m['name'] = 'IND', 'Independiente (maestro)'
        files = sorted(f for f in os.listdir(self.orig_dir)
                       if f.lower().endswith(('.xlsx', '.xlsm')) and not f.startswith('~$'))
        mdcs, others, used = [], [], set()
        for f in files:
            path = os.path.join(self.orig_dir, f)
            try:
                names = set(xlsx_io.sheet_xml_paths(path))
            except Exception as e:  # archivo corrupto o abierto
                others.append({'file': f, 'motivo': f'no se pudo leer ({e})'})
                continue
            if not {'PRICING', 'Dimensionamiento'} <= names:
                others.append({'file': f, 'motivo': 'no es un MdC (sin PRICING/Dimensionamiento)'})
                continue
            if f in cfg:
                m = dict(cfg[f])
            else:
                low = norm_nombre(f)
                m = None
                for pat, code, name, color in KNOWN:
                    if pat in low and code not in used:
                        m = {'code': code, 'name': name, 'color': color}
                        break
                if m is None:
                    stem = re.sub(r'[^A-Za-z0-9]+', '_', os.path.splitext(f)[0])[-14:]
                    m = {'code': stem, 'name': stem, 'color': FALLBACK_COLORS[len(mdcs) % len(FALLBACK_COLORS)]}
                m['file'] = f
            if m['code'] in used:                  # dos archivos con el mismo código se pisarían: _2, _3…
                base, k = m['code'], 2
                while f'{base}_{k}' in used:
                    k += 1
                m['code'] = m['name'] = f'{base}_{k}'
            used.add(m['code'])
            m['path'] = path
            mdcs.append(m)
        display = ['IND', 'IND_1', 'BLQ', 'B12', 'B13', 'B23', 'T123']
        order = {c: i for i, c in enumerate(display)}
        mdcs.sort(key=lambda m: (order.get(m['code'], 99), m['code']))
        self.mdcs, self.others = mdcs, others
        self._save_json('mdcs.json', [{k: m[k] for k in ('file', 'code', 'name', 'color')} for m in mdcs])
        self.codes = [m['code'] for m in mdcs]

    def reload(self):
        """Vuelve a descubrir los MdC de originales/ y los reindexa (tras subir o retirar archivos)."""
        if self.index_job.running or self.recalc_job.running:
            raise RuntimeError('Hay un indexado o recálculo en curso; espere a que termine.')
        with self.lock:
            self.meta, self.base_diff, self.matrix = {}, {}, {}
            self._unified.clear()
            self._raw_mem.clear()
            self.discover()
            self.index_job.running = True   # evita que la app se vea "lista" antes de arrancar el hilo
        self.start_index()

    # ------------------------------------------------------------------ indexado
    def start_index(self):
        t = threading.Thread(target=metricas.tarea('Leer los MdC (indexar)', self._index), daemon=True)
        t.start()

    def _cache_path(self, h, kind):
        d = os.path.join(self.cache_dir, h)
        os.makedirs(d, exist_ok=True)
        return os.path.join(d, kind + '.pkl')

    def _book_index(self, m):
        key = ('idx', m['code'])
        if key not in self._raw_mem:
            self._raw_mem[key] = cachepk.leer(self._cache_path(m['hash'], 'indice'))
        return self._raw_mem[key]

    def _sheet(self, m, sheet):
        """Celdas {addr: [contenido, valor]} de una hoja de un MdC (caché en disco, LRU en memoria)."""
        idx = self._book_index(m)
        if sheet not in idx:
            return None
        key = ('hoja', m['code'], sheet)
        with self._mem_lock:
            if key in self._raw_mem:
                self._raw_mem.move_to_end(key)
                return self._raw_mem[key]
        data = cachepk.leer(self._cache_path(m['hash'], 'h%03d' % idx[sheet]['n']))   # fuera del candado: disco
        with self._mem_lock:                       # recorrer el LRU mientras otro hilo lo cambia rompía la vista previa
            self._raw_mem[key] = data
            hojas = [k for k in self._raw_mem if k[0] == 'hoja']
            for k in hojas[:max(0, len(hojas) - 60)]:
                del self._raw_mem[k]
        return data

    def _en_procesos(self, fn, tareas, al_terminar=None, tope=TOPE_LECTURA):
        """Corre fn(*args) para cada tarea en procesos aparte (varios MdC a la vez). Si el equipo no permite
        procesos, sigue en este hilo. Un error de un archivo se propaga igual que antes."""
        if not tareas:
            return
        n = _hilos_indexado(len(tareas), tope)
        pendientes = list(tareas)
        if n > 1:
            from concurrent.futures import ProcessPoolExecutor, as_completed
            from concurrent.futures.process import BrokenProcessPool
            try:
                with ProcessPoolExecutor(max_workers=n) as ex:
                    futs = {ex.submit(fn, *t): t for t in pendientes}
                    for f in as_completed(futs):
                        f.result()
                        pendientes.remove(futs[f])
                        if al_terminar:
                            al_terminar(futs[f])
            except (BrokenProcessPool, OSError, PermissionError) as e:   # sin procesos: se sigue en este hilo
                print('indexado en paralelo no disponible, sigo de a uno:', e)
        for t in list(pendientes):
            fn(*t)
            if al_terminar:
                al_terminar(t)

    def _index(self):
        job = self.index_job
        job.running, job.error, job.done, job.total = True, None, 0, len(self.mdcs) + 1
        self._grafos_armando = True
        try:
            leer = []
            for m in self.mdcs:
                m['hash'] = md5(m['path'])
                if os.path.exists(self._cache_path(m['hash'], 'indice')):
                    job.done += 1
                else:
                    leer.append((m['path'], os.path.dirname(self._cache_path(m['hash'], 'indice'))))
            if leer:
                nombres = {m['path']: m['code'] for m in self.mdcs}
                job.workers = _hilos_indexado(len(leer))
                job.msg = (f'Leyendo {len(leer)} MdC ({job.workers} a la vez): '
                           + ', '.join(nombres[p] for p, _ in leer))

                def listo(t):
                    job.done += 1
                    job.msg = f'Leído {nombres[t[0]]} ({job.done}/{len(self.mdcs)})'
                self._en_procesos(indexar_libro, leer, listo)
            job.msg = 'Comparando MdC'
            self._build_meta()
            job.done += 1
            job.msg = 'Listo'
        except Exception as e:  # pragma: no cover
            import traceback; traceback.print_exc()
            job.error = str(e)
            self._grafos_armando = False
            return
        finally:
            job.running = False
        # ya está lista para usar; los grafos de «lo ligado» se arman aparte para no frenar la app
        sin_grafo = [(os.path.dirname(self._cache_path(m['hash'], 'indice')),) for m in self.mdcs
                     if not os.path.exists(self._cache_path(m['hash'], 'dependencias'))]
        try:
            self._en_procesos(grafo_libro, sin_grafo, tope=TOPE_GRAFOS)
        except Exception as e:  # noqa: BLE001 (se arma luego al pedirlo)
            print('grafos de dependencias:', e)
        finally:
            self._grafos_armando = False
        try:
            self.limpiar_cache()
        except Exception as e:  # noqa: BLE001 (solo libera espacio)
            print('limpieza de caché:', e)

    def limpiar_cache(self):
        """Libera disco: borra la caché de MdC que ya no están en el proyecto (retirados, reemplazados o eliminados)
        y comprime la caché vieja sin comprimir de los actuales. -> {'borradas', 'compactados', 'bytes_liberados'}"""
        actuales = {m.get('hash') for m in self.mdcs if m.get('hash')}
        if not actuales and self.mdcs:
            return {'borradas': 0, 'compactados': 0, 'bytes_liberados': 0}   # aún sin hash: no tocar nada
        antes = _tam_carpeta(self.cache_dir)
        borradas = compactados = 0
        for d in os.listdir(self.cache_dir):
            p = os.path.join(self.cache_dir, d)
            if not (os.path.isdir(p) and re.fullmatch(r'[0-9a-f]{32}', d)):
                continue
            if d not in actuales:
                shutil.rmtree(p, ignore_errors=True)
                borradas += 1
                continue
            for f in os.listdir(p):
                fp = os.path.join(p, f)
                if f.endswith('.pkl') and os.path.isfile(fp):
                    with open(fp, 'rb') as fh:
                        viejo = fh.read(1) == b'\x80'
                    if viejo:
                        try:
                            cachepk.guardar(cachepk.leer(fp), fp)
                            compactados += 1
                        except Exception:  # noqa: BLE001 (se queda como estaba)
                            pass
        return {'borradas': borradas, 'compactados': compactados, 'bytes_liberados': max(0, antes - _tam_carpeta(self.cache_dir))}

    def _meta_cache(self):
        clave = json.dumps([META_VERSION, [(m['code'], m['hash']) for m in self.mdcs]])
        return os.path.join(self.cache_dir, 'meta_%s.pkl' % hashlib.md5(clave.encode()).hexdigest())

    def _build_meta(self):
        cp = self._meta_cache()
        try:
            sheets, base_diff, matrix = cachepk.leer(cp)
        except (OSError, EOFError, pickle.UnpicklingError, ValueError):
            sheets, base_diff, matrix = self._comparar_libros()
            try:
                _guardar_pickle((sheets, base_diff, matrix), cp)
                for f in os.listdir(self.cache_dir):           # solo vale la del juego de archivos actual
                    if f.startswith('meta_') and f.endswith('.pkl') and os.path.join(self.cache_dir, f) != cp:
                        os.remove(os.path.join(self.cache_dir, f))
            except OSError:
                pass
        with self.lock:
            self.meta, self.base_diff, self.matrix = sheets, base_diff, matrix
            self._unified.clear()

    def _comparar_libros(self):
        sheets = OrderedDict()
        for m in self.mdcs:
            for s, d in self._book_index(m).items():
                e = sheets.setdefault(s, {'present': [], 'max_row': 0, 'max_col': 0, 'state': d['state'], 'widths': {}})
                e['present'].append(m['code'])
                e['max_row'] = max(e['max_row'], d['max_row'])
                e['max_col'] = max(e['max_col'], d['max_col'])
                if not e['widths'] and d.get('widths'):
                    e['widths'] = d['widths']
        n = len(self.mdcs)
        matrix = {(a, b): 0 for a in self.codes for b in self.codes}
        base_diff = {}
        for s in sheets:
            raws = [self._sheet(m, s) or {} for m in self.mdcs]
            addrs = set().union(*[set(r) for r in raws])
            diff = set()
            for a in addrs:
                cont = [r[a][0] if a in r else None for r in raws]
                c0 = cont[0]
                if all(x == c0 for x in cont):                # lo habitual: iguales en todos (sin canonizar)
                    continue
                cs = [canon(x) for x in cont]
                if len(set(cs)) > 1:
                    diff.add(a)
                    for i in range(n):
                        for j in range(i + 1, n):
                            if cs[i] != cs[j]:
                                matrix[(self.codes[i], self.codes[j])] += 1
                                matrix[(self.codes[j], self.codes[i])] += 1
            base_diff[s] = diff
            sheets[s]['cells'] = len(addrs)
        return sheets, base_diff, matrix

    @property
    def ready(self):
        return bool(self.meta) and not self.index_job.running

    # ------------------------------------------------------------------ ediciones sin efecto en el cálculo
    def grafo(self):
        """Grafo de dependencias compartido (vista «Lo ligado» y detección de ediciones inertes)."""
        if self._grafo is None:
            from .dependencias import Grafo
            self._grafo = Grafo(self)
        return self._grafo

    def _rangos_nombres(self, code):
        """[(hoja, c0, r0, c1, r1)] de los nombres definidos del MdC (INDIRECT puede llegar a cualquiera)."""
        k = ('rangos_nombres', code)
        if k not in self._raw_mem:
            from .condicional import nombres_libro
            from .dependencias import referencias
            out = []
            for t in nombres_libro(self.by_code(code)['path']).values():
                if '!' in t and not t.startswith('#'):
                    out += referencias('=' + t, '')
            self._raw_mem[k] = out
        return self._raw_mem[k]

    def es_pendiente(self, code, sheet, addr, eid):
        """¿Esta edición necesita recálculo? No, si se comprobó que ninguna fórmula depende de ella."""
        return (code, sheet, addr, eid) not in self._inertes

    def clasificar_inertes(self):
        """Marca como inertes las ediciones con valor (no fórmula) de las que no depende ninguna fórmula ni nombre
        definido: un comentario, una etiqueta, una nota. No piden recálculo. Conservador: ante la duda, se recalcula."""
        from openpyxl.utils import column_index_from_string as ci
        for (c, s, a), (content, eid) in list(self.overlay.items()):
            k = (c, s, a, eid)
            if k in self._chequeadas or c not in self.codes:
                continue
            self._chequeadas.add(k)
            if is_formula(content):
                continue                                   # su propio valor hay que calcularlo
            try:
                if self.grafo().dependientes(c, s, [a], limite=1)['total']:
                    continue
                col, fila = re.fullmatch(r'([A-Z]+)(\d+)', a).groups()
                cc, ff = ci(col), int(fila)
                if any(h == s and c0 <= cc <= c1 and r0 <= ff <= r1 for (h, c0, r0, c1, r1) in self._rangos_nombres(c)):
                    continue
            except Exception:                              # noqa: BLE001 (ante la duda, recalcular)
                continue
            self._inertes.add(k)

    # ------------------------------------------------------------------ registro de cambios (overlay)
    def _rebuild_overlay(self):
        ov = {}
        for e in self.journal:
            for c in e['cells']:
                ov[(c['code'], c['sheet'], c['addr'])] = (c['after'], e['id'])
        self.overlay = ov
        self._edited_sheets = {}
        for (code, s, a) in ov:
            self._edited_sheets.setdefault(s, set()).add(a)
        self._unified.clear()
        self._simcache = {}

    def original_content(self, code, sheet, addr):
        d = self._sheet(self.by_code(code), sheet)
        if not d:
            return None
        e = d.get(addr)
        return e[0] if e else None

    def by_code(self, code):
        for m in self.mdcs:
            if m['code'] == code:
                return m
        raise KeyError(code)

    # ------------------------------------------------------------------ versiones / valores
    def latest_recalc(self):
        for v in reversed(self.versions):
            if v.get('recalc'):
                return v
        return None

    def recalc_vigente(self, code, v=None):
        """Ruta recalculada válida de ese MdC en la versión v (sin v: la versión recalculada más nueva que siga
        valiendo para ese MdC, ver _version_valida), o None.
        No vale si el original es más nuevo (se editó en Excel, se releyó o se subió otro archivo), ni si ese
        recálculo incluye ediciones del MdC que después se deshicieron."""
        if v is None:
            v = self._version_valida(code)
        if not v or code not in (v.get('recalc') or {}):
            return None
        firma = self._firma().get(code)
        if not firma:
            return None                                  # sin ediciones (p. ej. se deshicieron): valen las del original
        if 'firma' in v and set(v['firma'].get(code) or ()) - set(firma):
            return None                                  # trae ediciones deshechas (p. ej. un paquete deshecho)
        path = v['recalc'][code]
        try:
            orig = self.by_code(code)['path']
            if os.path.abspath(path) == os.path.abspath(orig):
                return None                              # sin cambios: valores guardados del original
            if os.path.getmtime(orig) > os.path.getmtime(path):
                return None                              # el original cambió después de ese recálculo
        except (KeyError, OSError):
            return None
        return path

    def _version_valida(self, code):
        """La versión recalculada más nueva de ese MdC cuyo recálculo sigue valiendo (sin ediciones deshechas
        después). Lo normal es la última; tras deshacer algo ya recalculado, una anterior. None si no hay."""
        firma = set(self._firma().get(code) or ())
        for v in reversed(self.versions):
            if code in (v.get('recalc') or {}) and not ('firma' in v and set(v['firma'].get(code) or ()) - firma):
                return v
        return None

    def _values_override(self, code, sheet):
        """Valores recalculados de la versión recalculada vigente de ese MdC (si existe y sigue valiendo)."""
        v = self._version_valida(code)
        path = self.recalc_vigente(code, v)
        if path is None:
            return None, None
        key = ('vals', path, sheet)
        if key not in self._raw_mem:
            d = xlsx_io.ruta_larga(path + '.valores')
            idx_p = os.path.join(d, 'indice.json')
            if not os.path.exists(idx_p):
                self._store_values(path)
            with open(idx_p, encoding='utf-8') as fh:
                idx = json.load(fh)
            data = {}
            if sheet in idx:
                data = cachepk.leer(os.path.join(d, idx[sheet]))
            self._raw_mem[key] = data
        return self._raw_mem[key], set(v['entries'])

    @staticmethod
    def _store_values(path):
        data = xlsx_io.read_values(path)
        d = xlsx_io.ruta_larga(path + '.valores')
        os.makedirs(d, exist_ok=True)
        idx = {}
        for n, (s, vals) in enumerate(data.items()):
            idx[s] = 'h%03d.pkl' % n
            cachepk.guardar(vals, os.path.join(d, idx[s]))
        with open(os.path.join(d, 'indice.json'), 'w', encoding='utf-8') as fh:
            json.dump(idx, fh, ensure_ascii=False)

    # ------------------------------------------------------------------ formato y comentarios de Excel
    def formato(self, code, sheet):
        """{'excel': {celda: [relleno, letra, negrita]}, 'comentarios': {celda: {autor, texto}}} del archivo del MdC."""
        m = self.by_code(code)
        key = ('fmt', code, sheet)
        if key in self._raw_mem:
            return self._raw_mem[key]
        h = m.get('hash')
        idx = self._book_index(m) if h else {}
        cp = self._cache_path(h, 'f%03d' % idx[sheet]['n']) if h and sheet in idx else None
        if cp and os.path.exists(cp):
            data = cachepk.leer(cp)
        else:
            paths = xlsx_io.sheet_xml_paths(m['path'])
            if sheet not in paths:
                return {'excel': {}, 'comentarios': {}}
            xk = ('xfs', code)
            if xk not in self._raw_mem:
                self._raw_mem[xk] = xlsx_io.estilos_libro(m['path'])
            data = {'excel': xlsx_io.estilos_hoja(m['path'], paths[sheet], self._raw_mem[xk]),
                    'comentarios': xlsx_io.comentarios_hoja(m['path'], paths[sheet])}
            if cp:
                cachepk.guardar(data, cp)
        self._raw_mem[key] = data
        return data

    def formato_cf(self, code, sheet):
        """Formato condicional de Excel evaluado con los valores vigentes del MdC: {celda: [relleno, letra, negrita]}."""
        from . import condicional as CF
        m = self.by_code(code)
        key = ('cf', code, sheet)
        if key not in self._raw_mem:
            paths = xlsx_io.sheet_xml_paths(m['path'])
            if sheet not in paths:
                self._raw_mem[key] = []
            else:
                dk = ('dxfs', code)
                if dk not in self._raw_mem:
                    self._raw_mem[dk] = CF.dxfs_libro(m['path'])
                dx, tema = self._raw_mem[dk]
                self._raw_mem[key] = CF.reglas_hoja(m['path'], paths[sheet], dx, tema)
            nk = ('nombres', code)
            if nk not in self._raw_mem:
                self._raw_mem[nk] = CF.nombres_libro(m['path'])
        reglas = self._raw_mem[key]
        if not reglas:
            return {}, {'reglas': 0, 'omitidas': 0}
        i = self.codes.index(code)
        def getv(h, a):
            row = self.unified(h)['cells'].get(a) if h in self._book_index(m) else None
            return row[i][1] if row else None
        from openpyxl.utils import column_index_from_string as ci
        existentes = []
        for a in self.unified(sheet)['cells']:
            mm = re.match(r'([A-Z]+)(\d+)', a)
            existentes.append((ci(mm.group(1)), int(mm.group(2))))
        return CF.evaluar(reglas, sheet, getv, existentes, self._raw_mem.get(('nombres', code)))

    # notas de la app: color y comentario por celda, guardados en notas.json (no tocan los xlsx)
    def notas(self, clave=None, sheet=None):
        n = self._load_json('notas.json', {}) or {}
        if clave is None:
            return n
        return (n.get(clave, {}) or {}).get(sheet, {}) if sheet else n.get(clave, {})

    def anotar(self, claves, sheet, celdas, color=None, nota=None):
        """Aplica color (hex, '' = quitar) y/o nota (texto, '' = quitar) a las celdas en cada clave (código de MdC
        o «archivo:<nombre>»). None = no tocar ese campo."""
        with self.lock:
            n = self._load_json('notas.json', {}) or {}
            for k in claves:
                hoja = n.setdefault(k, {}).setdefault(sheet, {})
                for a in celdas:
                    a = a.upper()
                    e = dict(hoja.get(a, {}))
                    if color is not None:
                        if color:
                            e['color'] = color
                        else:
                            e.pop('color', None)
                    if nota is not None:
                        if nota.strip():
                            e['nota'] = nota.strip()
                        else:
                            e.pop('nota', None)
                    if e.get('color') or e.get('nota'):
                        e['ts'] = now_iso()
                        hoja[a] = e
                    else:
                        hoja.pop(a, None)
                if not hoja:
                    n[k].pop(sheet, None)
            self._save_json('notas.json', n)
            return n

    # ------------------------------------------------------------------ hoja unificada
    def unified(self, sheet):
        """{addr: [[contenido, valor, flags] por MdC]}, diff set. flags: 1 editado, 2 desactualizado."""
        with self.lock:
            if sheet in self._unified:
                self._unified.move_to_end(sheet)
                return self._unified[sheet]
            cells = {}
            n = len(self.mdcs)
            for i, m in enumerate(self.mdcs):
                d = self._sheet(m, sheet)
                if not d:
                    continue
                vals, included = self._values_override(m['code'], sheet)
                for a, (c, v) in d.items():
                    row = cells.get(a)
                    if row is None:
                        row = cells[a] = [[None, None, 0] for _ in range(n)]
                    row[i][0] = c
                    calc = is_formula(c) or isinstance(c, dict)     # una constante vale lo que dice el archivo
                    row[i][1] = vals.get(a) if (vals is not None and calc) else v
                if vals is not None:
                    for a, v in vals.items():
                        if a in d and not (is_formula(d[a][0]) or isinstance(d[a][0], dict)):
                            continue
                        row = cells.get(a)
                        if row is None:
                            row = cells[a] = [[None, None, 0] for _ in range(n)]
                        row[i][1] = v
            idx = {c: i for i, c in enumerate(self.codes)}
            editadas = self._edited_sheets.get(sheet, ())
            # una vez por MdC, no por celda: con miles de celdas editadas, armar la hoja tardaba ~10 s
            vo = {code: self._values_override(code, sheet) for code in self.codes} if editadas else {}
            for a in editadas:
                for code in self.codes:
                    ov = self.overlay.get((code, sheet, a))
                    if ov is None:
                        continue
                    i = idx[code]
                    row = cells.get(a)
                    if row is None:
                        row = cells[a] = [[None, None, 0] for _ in range(n)]
                    content, eid = ov
                    row[i][0] = content
                    row[i][2] |= 1
                    vals_r, included = vo[code]
                    if included is None or eid not in included:
                        row[i][2] |= 2
                        row[i][1] = None if is_formula(content) else content
                    elif not (is_formula(content) or isinstance(content, dict)):
                        row[i][1] = content              # constante editada: su valor es ella misma
                    elif vals_r is not None:
                        row[i][1] = vals_r.get(a)        # constante que pasó a fórmula: el valor recalculado
            # margen en vivo: precios simulados al instante (exactos) mientras no se recalcula
            for code in self.codes:
                sim = (self._sim_margen(code) or {}).get(sheet)
                if not sim:
                    continue
                i = idx[code]
                for a, v in sim.items():
                    row = cells.get(a)
                    if row is None or row[i][2] & 1:
                        continue
                    row[i][1] = v
                    row[i][2] |= 4
            diff = set()
            for a in set(self.base_diff.get(sheet, ())) | set(self._edited_sheets.get(sheet, ())):
                row = cells.get(a)
                if row and len(set(canon(x[0]) for x in row)) > 1:
                    diff.add(a)
            u = {'cells': cells, 'diff': diff}
            self._unified[sheet] = u
            while len(self._unified) > 10:
                self._unified.popitem(last=False)
            return u

    # ------------------------------------------------------------------ margen en vivo
    MESA_IDS = {'HELP-UNIT', 'RFP-01', 'RFP-02', 'RFP-03', 'RFP-04', 'RFP-05'}
    HOJAS_ANEXO_MDC = {'02_Servicios': (8, 42), '03_Bloques': (8, 42), '04_Combinaciones': (8, 77), '05_Integral': (8, 42)}

    def _valor_base(self, code, sheet, addr):
        """Valor calculado vigente (última versión recalculada u original), sin el registro pendiente."""
        vals, _ = self._values_override(code, sheet)
        if vals is not None:
            return vals.get(addr)
        e = (self._sheet(self.by_code(code), sheet) or {}).get(addr)
        return e[1] if e else None

    def _perfil_ls(self, code):
        out = {}
        for r in range(120, 200):
            b = self.original_content(code, 'PRICING', f'B{r}')
            name = self._valor_base(code, 'PRICING', f'D{r}')
            mm = re.search(r"LS(\d+)'?!", str(b))
            if mm and isinstance(name, str):
                out.setdefault(name.strip(), int(mm.group(1)))
        return out

    def factores_margen(self, code):
        """{LS: factor} si hay cambios de margen (DASHBOARD!C9:C18 o D6) sin recalcular en ese MdC; si no, None.
        Factor exacto por LS: (1 − m0 − t) / (1 − m1 − t)."""
        v = self._version_valida(code)
        inc = set(v['entries']) if v and self.recalc_vigente(code, v) else set()
        if not any(c == code and s == 'DASHBOARD' and eid not in inc and re.fullmatch(r'C(9|1[0-8])|D6', a)
                   for (c, s, a), (_, eid) in self.overlay.items()):
            return None
        num = lambda x: float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else None
        base = lambda s, a: self._valor_base(code, s, a)

        def contenido(a):
            ov = self.overlay.get((code, 'DASHBOARD', a))
            return ov[0] if ov else self.original_content(code, 'DASHBOARD', a)

        def margen(a, prof=0):
            c = contenido(a)
            if num(c) is not None:
                return num(c)
            if isinstance(c, str) and prof < 6:
                m = re.fullmatch(r'=\+?\$?([A-Z]{1,3})\$?(\d+)', c.replace(' ', ''))
                if m:
                    return margen(m.group(1) + m.group(2), prof + 1)
            return num(base('DASHBOARD', a))
        f = {}
        for i in range(1, 11):
            m0, m1 = num(base('DASHBOARD', f'C{8 + i}')), margen(f'C{8 + i}')
            t = (num(base('CONFIGURATION', 'C79')) or 0) + (num(base('CONFIGURATION', f'C{85 + i}')) or 0)
            f[i] = 1.0 if m0 is None or m1 is None or 1 - m1 - t <= 0 else (1 - m0 - t) / (1 - m1 - t)
        return f if any(abs(x - 1) > 1e-15 for x in f.values()) else None

    def _sim_margen(self, code):
        if not hasattr(self, '_simcache'):
            self._simcache = {}
        if code in self._simcache:
            return self._simcache[code]
        res = None
        try:
            f = self.factores_margen(code)
        except KeyError:
            f = None
        if f:
            res = {}
            base = lambda s, a: self._valor_base(code, s, a)

            def esc(sheet, addr, k):
                val = base(sheet, addr)
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    res.setdefault(sheet, {})[addr] = val * k
            for i in range(1, 11):
                for col in 'DEFGHIJK':
                    esc('PRICING', f'{col}{15 + i}', f[i])
                esc('DASHBOARD', f'D{8 + i}', f[i])
                for col in 'CDEFGH':
                    esc('INCOMES DETAIL', f'{col}{12 + i}', f[i])
            pr = res.get('PRICING', {})
            for col in 'FGH':
                vs = [pr.get(f'{col}{r}', base('PRICING', f'{col}{r}')) for r in range(16, 26)]
                if all(isinstance(x, (int, float)) for x in vs if x is not None):
                    pr[f'{col}27'] = sum(x for x in vs if x is not None)
            ds = res.get('DASHBOARD', {})
            vs = [ds.get(f'D{r}', base('DASHBOARD', f'D{r}')) for r in range(9, 19)]
            if all(isinstance(x, (int, float)) for x in vs if x is not None):
                ds['D20'] = sum(x for x in vs if x is not None)
            mapa = self._perfil_ls(code)
            for r in range(229, 259):                          # tabla de precios por perfil (la lee el Anexo)
                ls = mapa.get(str(base('PRICING', f'B{r}') or '').strip())
                if ls:
                    for col in ('D', 'E', 'F', 'X', 'Y', 'Z', 'AA', 'AB'):
                        esc('PRICING', f'{col}{r}', f[ls])
            for r in range(93, 99):                            # fee de Mesa (LS1)
                esc('PRICING', f'G{r}', f[1])
            for sheet, (r0, r1) in self.HOJAS_ANEXO_MDC.items():
                for r in range(r0, r1 + 1):
                    rid = base(sheet, f'D{r}')
                    if not rid:
                        continue
                    ls = 1 if rid in self.MESA_IDS else mapa.get(str(base(sheet, f'E{r}') or '').strip())
                    if ls:
                        for col in 'HJLNP':
                            esc(sheet, f'{col}{r}', f[ls])
        self._simcache[code] = res
        return res

    def sheet_info(self, sheet):
        meta = self.meta[sheet]
        u = self.unified(sheet)
        diff_rows = sorted({split_addr(a)[1] for a in u['diff']})
        edit_rows = sorted({split_addr(a)[1] for a in self._edited_sheets.get(sheet, ())})
        max_r, max_c = meta['max_row'], meta['max_col']
        for a in self._edited_sheets.get(sheet, ()):
            c, r = split_addr(a)
            max_r, max_c = max(max_r, r), max(max_c, ci(c))
        order = lambda z: (split_addr(z)[1], ci(split_addr(z)[0]))
        diff_cells = sorted(u['diff'], key=order)
        edit_cells = sorted(self._edited_sheets.get(sheet, ()), key=order)
        return {'sheet': sheet, 'max_row': max(max_r, 1), 'max_col': max(max_c, 1), 'widths': meta['widths'],
                'diff_cells': diff_cells, 'edit_cells': edit_cells,
                'present': meta['present'], 'state': meta['state'], 'diff_rows': diff_rows,
                'edit_rows': edit_rows, 'n_diff': len(u['diff'])}

    def block(self, sheet, r0, r1, c0, c1, active):
        u = self.unified(sheet)
        ai = self.codes.index(active) if active in self.codes else 0
        out = []
        for a, row in u['cells'].items():
            col, r = split_addr(a)
            if r < r0 or r > r1:
                continue
            c = ci(col)
            if c < c0 or c > c1:
                continue
            content = row[ai][0]
            flags = 0
            if a in u['diff']: flags |= 1
            if any(x[2] & 1 for x in row): flags |= 2
            if row[ai][2] & 2: flags |= 4
            if row[ai][2] & 4: flags |= 32           # simulado al instante (margen)
            if is_formula(content): flags |= 8
            if isinstance(content, dict): flags |= 16
            shown = content['array'] if isinstance(content, dict) else content
            out.append([r, c, [x[1] for x in row], shown, flags])
        return out

    # ------------------------------------------------------------------ contexto de celda
    def labels(self, sheet, addr, active):
        u = self.unified(sheet)
        ai = self.codes.index(active) if active in self.codes else 0
        col, r = split_addr(addr)
        cidx = ci(col)
        row_lab = []
        for k in range(1, min(cidx, 7)):
            e = u['cells'].get(f'{gl(k)}{r}')
            if e:
                v = e[ai][1] if e[ai][1] is not None else e[ai][0]
                if isinstance(v, str) and v and not v.startswith('='):
                    row_lab.append(v.strip()[:60])
        col_lab = ''
        for rr in range(min(r - 1, 12), 0, -1):
            e = u['cells'].get(f'{col}{rr}')
            if e:
                v = e[ai][1] if e[ai][1] is not None else e[ai][0]
                if isinstance(v, str) and v and not v.startswith('='):
                    col_lab = v.strip()[:60]
                    break
        return ' · '.join(row_lab[:3]), col_lab

    def cell_detail(self, sheet, addr, active):
        u = self.unified(sheet)
        row = u['cells'].get(addr) or [[None, None, 0] for _ in self.codes]
        rl, cl = self.labels(sheet, addr, active)
        per = []
        for i, m in enumerate(self.mdcs):
            content, value, flags = row[i]
            per.append({'code': m['code'], 'name': m['name'], 'color': m['color'],
                        'content': content['array'] if isinstance(content, dict) else content,
                        'array': isinstance(content, dict), 'value': value,
                        'edited': bool(flags & 1), 'stale': bool(flags & 2),
                        'original': self.original_content(m['code'], sheet, addr),
                        'present': m['code'] in self.meta.get(sheet, {}).get('present', [])})
        groups = OrderedDict()
        for p in per:
            groups.setdefault(json.dumps(canon(p['content']), default=str), []).append(p['code'])
        return {'sheet': sheet, 'addr': addr, 'row_label': rl, 'col_label': cl, 'per': per,
                'groups': list(groups.values()), 'diff': addr in u['diff']}

    # ------------------------------------------------------------------ edición
    def edit(self, sheet, changes, label=''):
        """changes: lista de {addr, code, content}. Devuelve la entrada del registro."""
        with self.lock:
            cells = []
            for ch in changes:
                code, addr = ch['code'], ch['addr'].upper()
                hoja = ch.get('sheet') or sheet                # cortar/pegar entre hojas: una sola entrada
                if code not in self.meta.get(hoja, {}).get('present', []):
                    continue
                if not re.fullmatch(r'[A-Z]{1,3}\d+', addr):
                    raise ValueError(f'Celda inválida: {addr}')
                cur = self.overlay.get((code, hoja, addr))
                before = cur[0] if cur else self.original_content(code, hoja, addr)
                if isinstance(before, dict):
                    raise ValueError(f'{addr} es parte de una fórmula matricial; edítela en Excel.')
                after = ch['content']
                if igual(before, after) and is_formula(before) == is_formula(after):
                    continue
                cells.append({'code': code, 'sheet': hoja, 'addr': addr, 'before': before, 'after': after})
            if not cells:
                return None
            entry = {'id': uuid.uuid4().hex[:8], 'ts': now_iso(), 'label': label, 'cells': cells}
            from .acceso import USUARIO
            if USUARIO.get():
                entry['usuario'] = USUARIO.get()              # quién lo hizo (modo red)
            self.journal.append(entry)
            self._save_json('journal.json', self.journal)
            self._rebuild_overlay()
            return entry

    def contenido_actual(self, code, sheet, addr):
        cur = self.overlay.get((code, sheet, addr.upper()))
        return cur[0] if cur else self.original_content(code, sheet, addr.upper())

    def valor_actual(self, code, sheet, addr):
        """Valor de una celda hoy: lo editado si es un dato; si es fórmula, el último calculado."""
        c = self.contenido_actual(code, sheet, addr)
        return c if c is not None and not is_formula(c) and not isinstance(c, dict) else self._valor_base(code, sheet, addr)

    def rehacer(self, entry):
        """Vuelve a aplicar una entrada deshecha (Ctrl+Y). Solo si sus celdas siguen como las dejó el deshacer."""
        with self.lock:
            if not entry.get('id') or not entry.get('cells'):
                raise ValueError('Nada que rehacer.')
            if any(e['id'] == entry['id'] for e in self.journal):
                raise ValueError('Esa edición ya está aplicada.')
            for c in entry['cells']:
                if c['code'] not in self.codes:
                    raise ValueError(f"El MdC {c['code']} ya no está en el proyecto.")
                if not igual(self.contenido_actual(c['code'], c['sheet'], c['addr']), c['before']):
                    raise ValueError(f"{c['sheet']}!{c['addr']} cambió después de deshacer; no se puede rehacer.")
            e = {'id': entry['id'], 'ts': now_iso(), 'label': entry.get('label', ''),
                 'cells': [{k: c[k] for k in ('code', 'sheet', 'addr', 'before', 'after')} for c in entry['cells']]}
            from .acceso import USUARIO
            if USUARIO.get() or entry.get('usuario'):
                e['usuario'] = USUARIO.get() or entry.get('usuario')
            self.journal.append(e)
            self._save_json('journal.json', self.journal)
            self._rebuild_overlay()
            return e

    def revert(self, entry_id):
        with self.lock:
            self.journal = [e for e in self.journal if e['id'] != entry_id]
            self._save_json('journal.json', self.journal)
            self._rebuild_overlay()

    def pending_by_code(self):
        saved = set(self.versions[-1]['entries']) if self.versions else set()
        out = {c: {'celdas': 0, 'sin_guardar': 0} for c in self.codes}
        for (code, s, a), (content, eid) in self.overlay.items():
            if code not in out:   # MdC retirado del espacio de trabajo
                continue
            if igual(content, self.original_content(code, s, a)):
                continue
            out[code]['celdas'] += 1
            if eid not in saved:
                out[code]['sin_guardar'] += 1
        return out

    def journal_rows(self):
        rows = []
        for e in self.journal:
            for c in e['cells']:
                rows.append([e['ts'], e['id'], e.get('usuario', ''), e.get('label', ''), c['code'], c['sheet'], c['addr'],
                             '' if c['before'] is None else str(c['before']),
                             '' if c['after'] is None else str(c['after'])])
        return rows

    def journal_csv(self):
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=';')
        w.writerow(['fecha', 'id_cambio', 'usuario', 'descripcion', 'mdc', 'hoja', 'celda', 'antes', 'despues'])
        w.writerows(self.journal_rows())
        return buf.getvalue()

    # ------------------------------------------------------------------ guardar versión
    def ediciones(self, code):
        """{hoja: {celda: contenido}} del registro que dejan ese MdC distinto de su original."""
        edits = {}
        for (c, s, a), (content, _) in self.overlay.items():
            if c == code and not igual(content, self.original_content(c, s, a)):
                edits.setdefault(s, {})[a] = content
        return edits

    def escribir_editado(self, m, dst, edits=None, aparte=False):
        """Copia del MdC con las ediciones del registro, escrita en el XML: mismo archivo que el original (formato,
        gráficos, vínculos, macros) salvo esas celdas; Excel recalcula al abrir. -> n.º de celdas editadas.
        edits: las ediciones ya tomadas (si no, las del registro ahora). aparte: escribir en otro proceso."""
        edits = self.ediciones(m['code']) if edits is None else edits
        if not edits:
            copiar_liviano(m['path'], dst)              # p. ej. en cada versión: los MdC sin cambios no ocupan disco
            return 0
        translated = {}
        for s in edits:
            d = self._sheet(m, s) or {}
            translated[s] = {a: e[0] for a, e in d.items() if is_formula(e[0])}
        edits, plan = preparar_vinculos(self, m['code'], m['path'], edits)
        if aparte:
            procesos.en_proceso(xlsx_io.write_package, m['path'], dst, edits, translated, plan)
        else:
            xlsx_io.write_package(m['path'], dst, edits, translated, plan)
        return sum(len(v) for v in edits.values())

    def save_version(self, note=''):
        """Escribe los MdC con lo editado en una carpeta de versión. Las ediciones se toman con el candado (al
        instante) y los archivos se escriben sin él, varios a la vez en procesos aparte: antes, quien editaba mientras
        otro guardaba esperaba todo el guardado (~14 s con 6 MdC). Lo editado durante el guardado queda para la
        próxima versión (la firma de esta es la de lo que lleva)."""
        with self._guardando:
            with self.lock:
                vid = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
                while os.path.exists(os.path.join(self.out_dir, vid)) or any(x['id'] == vid for x in self.versions):
                    vid += '_'                             # dos versiones en el mismo segundo
                vdir = os.path.join(self.out_dir, vid)
                os.makedirs(vdir, exist_ok=True)
                mdcs = [dict(m) for m in self.mdcs]
                foto = {m['code']: self.ediciones(m['code']) for m in mdcs}
                registro, entries, firma = self.journal_csv(), [e['id'] for e in self.journal], self._firma()
            files = {m['code']: os.path.join(vdir, m['file']) for m in mdcs}
            from concurrent.futures import ThreadPoolExecutor
            with ThreadPoolExecutor(max_workers=max(1, procesos.MAX_PROCESOS)) as ex:
                for f in [ex.submit(self.escribir_editado, m, files[m['code']], foto[m['code']], True) for m in mdcs]:
                    f.result()                             # un error se propaga igual que antes
            with open(os.path.join(vdir, 'registro_cambios.csv'), 'w', encoding='utf-8-sig', newline='') as fh:
                fh.write(registro)
            v = {'id': vid, 'ts': now_iso(), 'dir': vdir, 'note': note, 'files': files,
                 'entries': entries, 'recalc': None, 'firma': firma}
            with self.lock:
                self.versions.append(v)
                self._save_json('versiones.json', self.versions)
            return v

    # ------------------------------------------------------------------ recálculo con LibreOffice
    _soffice_memo = (0.0, None)

    @staticmethod
    def soffice_path():
        """Ruta de LibreOffice o None. Se recuerda 60 s: buscar en el PATH tarda ~0,1 s y /api/estado lo pide en
        cada consulta (cada 1–2,5 s por persona conectada)."""
        import time
        hora, p = Workspace._soffice_memo
        if time.monotonic() - hora < 60:
            return p
        p = Workspace._buscar_soffice()
        Workspace._soffice_memo = (time.monotonic(), p)
        return p

    @staticmethod
    def _buscar_soffice():
        for name in ('soffice', 'libreoffice'):
            p = shutil.which(name)
            if p:
                return p
        for p in (r'C:\Program Files\LibreOffice\program\soffice.exe',
                  r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
                  '/Applications/LibreOffice.app/Contents/MacOS/soffice'):
            if os.path.exists(p):
                return p
        return None

    @staticmethod
    def excel_disponible():
        """Windows con Microsoft Excel y pywin32: se puede recalcular con Excel si no hay LibreOffice."""
        if os.name != 'nt':
            return False
        import importlib.util
        if not importlib.util.find_spec('win32com'):
            return False
        try:
            import winreg
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, 'Excel.Application'))
            return True
        except OSError:
            return False

    def recalculador(self):
        """'LibreOffice', 'Excel' o None."""
        if self.soffice_path():
            return 'LibreOffice'
        if not hasattr(self, '_excel_ok'):
            self._excel_ok = self.excel_disponible()
        return 'Excel' if self._excel_ok else None

    def puede_recalcular(self):
        return self.recalculador() is not None

    @staticmethod
    def _excel_app():
        """Una instancia de Excel oculta, en cálculo manual (así cada libro se calcula una sola vez)."""
        import win32com.client
        xl = win32com.client.DispatchEx('Excel.Application')
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        xl.EnableEvents = False
        xl.ScreenUpdating = False
        tmp = xl.Workbooks.Add()                          # Calculation solo se puede cambiar con un libro abierto
        xl.Calculation = -4135                            # xlCalculationManual: no calcula al abrir
        xl.CalculateBeforeSave = False
        tmp.Close(SaveChanges=False)
        return xl

    @staticmethod
    def _recalc_excel(src, out, xl):
        """Recalcula src con Excel y deja el resultado en out. Excel trabaja en una carpeta temporal de ruta corta
        (no abre ni guarda rutas de más de 218 caracteres); luego se mueve a out."""
        tmp = tempfile.mkdtemp(prefix='mdc_xl_')
        try:
            t = os.path.join(tmp, 'libro' + os.path.splitext(out)[1])
            if not xlsx_io.sin_ruta_absoluta(xlsx_io.ruta_larga(src), t):    # vínculos relativos: ver xlsx_io
                shutil.copyfile(xlsx_io.ruta_larga(src), t)
            wb = xl.Workbooks.Open(t, UpdateLinks=0, ReadOnly=False)
            try:
                xl.CalculateFull()
                xl.Calculation = -4105                    # automático otra vez (nada queda pendiente: no recalcula)
                wb.Save()
                xl.Calculation = -4135
            finally:
                wb.Close(SaveChanges=False)
            shutil.move(t, xlsx_io.ruta_larga(out))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def start_recalc(self, vid=None):
        v = next((x for x in self.versions if x['id'] == vid), None) if vid else (self.versions[-1] if self.versions else None)
        if v is None:
            raise ValueError('Primero guarde una versión.')
        if not self.puede_recalcular():
            raise ValueError('No se encontró LibreOffice ni Excel con pywin32. Instale LibreOffice, o «pip install pywin32» '
                             'si tiene Excel, o abra los archivos de la versión en Excel (se recalculan al abrir).')
        threading.Thread(target=metricas.tarea('Recalcular', self._recalc), args=(v,), daemon=True).start()

    def _firma(self):
        """Por MdC, las entradas del registro que lo afectan: si cambia, ese MdC necesita recalcularse.
        Se guarda mientras no cambien el registro, las ediciones inertes ni los MdC (recorrer el registro en cada
        llamada hacía lenta la grilla tras editar). Devuelve una copia: quien la reciba puede guardarla o cambiarla."""
        ov = self.overlay
        clave = (id(ov), len(ov), len(self._inertes), tuple(self.codes))
        memo = getattr(self, '_firma_memo', None)
        if memo is None or memo[0] != clave or memo[1] is not ov:
            f = {c: set() for c in self.codes}
            for (c, s, a), (_, eid) in ov.items():
                if c in f and (c, s, a, eid) not in self._inertes:
                    f[c].add(eid)
            memo = self._firma_memo = (clave, ov, {c: sorted(v) for c, v in f.items()})
        return {c: list(v) for c, v in memo[2].items()}

    def codigos_pendientes(self):
        """MdC cuyo registro de cambios no coincide con la última versión recalculada."""
        prev = self.latest_recalc()
        firma = self._firma()
        if not prev or 'firma' not in prev:
            return [c for c in self.codes if firma[c]]
        pf = prev['firma']
        rec = prev.get('recalc') or {}
        # un MdC sin ediciones no se recalcula: sus valores son los del original (aunque el último recálculo tuviera
        # ediciones que después se deshicieron)
        return [c for c in self.codes if firma[c] and (firma[c] != pf.get(c, []) or c not in rec)
                or (firma[c] and c in rec and self.recalc_vigente(c, prev) is None
                    and os.path.abspath(rec[c]) != os.path.abspath(self.by_code(c)['path']))]

    def recalc_parcial(self, nota='Recálculo automático'):
        """Guarda versión y recalcula SOLO los MdC con cambios; los demás conservan sus valores válidos."""
        pend = self.codigos_pendientes()
        if not pend:
            return None
        prev = self.latest_recalc()
        v = self.save_version(nota)
        base = {}
        for m in self.mdcs:
            c = m['code']
            if c in pend:
                continue
            base[c] = self.recalc_vigente(c, prev) or m['path']
        prev_paths = {c: self.recalc_vigente(c, prev) or self.by_code(c)['path'] for c in pend}

        def impacto():                                   # antes de dar el recálculo por terminado
            self.recalc_job.msg = 'Comparando valores antes y después…'
            try:
                v['impacto'] = {c: self._impacto(c, prev_paths[c], v['recalc'][c]) for c in pend if c in (v.get('recalc') or {})}
                with self.lock:
                    self._save_json('versiones.json', self.versions)
            except Exception as e:  # el impacto es informativo
                v['impacto_error'] = str(e)
        self.recalc_job.firma = v['firma']                # para saber si hubo ediciones durante el recálculo
        self._recalc(v, solo=set(pend), base=base, despues=impacto)
        self.recalc_job.firma = None
        try:
            self.podar_versiones()
        except Exception as e:  # noqa: BLE001 (solo libera espacio)
            print('podar versiones:', e)
        return v

    def podar_versiones(self, maximo=None):
        """Borra las versiones automáticas viejas (las que crea la app al recalcular o descargar) y deja las últimas
        `maximo`. Nunca toca las guardadas a mano ni la última recalculada (de ahí salen los valores vigentes).
        -> {'borradas': n, 'bytes_liberados': b}"""
        maximo = MAX_VERSIONES_AUTO if maximo is None else maximo
        with self.lock:
            vigente = self.latest_recalc()
            auto = [v for v in self.versions if v.get('note') in NOTAS_AUTO]
            sobran = [v for v in auto[:max(0, len(auto) - maximo)] if v is not vigente]
            if not sobran:
                return {'borradas': 0, 'bytes_liberados': 0}
            base = os.path.realpath(self.out_dir)
            liberados = 0
            for v in sobran:
                d = os.path.realpath(v.get('dir') or '')
                if d.startswith(base + os.sep) and os.path.isdir(d):
                    liberados += _tam_carpeta(d)
                    shutil.rmtree(xlsx_io.ruta_larga(d), ignore_errors=True)   # rutas largas en Windows
            ids = {v['id'] for v in sobran}
            self.versions = [v for v in self.versions if v['id'] not in ids]
            self._save_json('versiones.json', self.versions)
        return {'borradas': len(sobran), 'bytes_liberados': liberados}

    def _valores_libro(self, code, path):
        m = self.by_code(code)
        if os.path.abspath(path) == os.path.abspath(m['path']):
            return {s: {a: e[1] for a, e in (self._sheet(m, s) or {}).items()} for s in self._book_index(m)}
        d = xlsx_io.ruta_larga(path + '.valores')
        if not os.path.exists(os.path.join(d, 'indice.json')):
            self._store_values(path)
        with open(os.path.join(d, 'indice.json'), encoding='utf-8') as fh:
            idx = json.load(fh)
        out = {}
        for s, f in idx.items():
            out[s] = cachepk.leer(os.path.join(d, f))
        return out

    def _impacto(self, code, antes_path, despues_path):
        """Qué cambió de verdad al recalcular: celdas con valor distinto por hoja, líneas del Anexo y totales."""
        A, B = self._valores_libro(code, antes_path), self._valores_libro(code, despues_path)
        num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
        distinto = lambda a, b: (abs(a - b) > 1e-9 * max(1, abs(a))) if num(a) and num(b) else a != b
        por_hoja, total = [], 0
        for s in B:
            a_, b_ = A.get(s, {}), B[s]
            n = sum(1 for k in set(a_) | set(b_) if distinto(a_.get(k), b_.get(k)))
            if n:
                por_hoja.append([s, n]); total += n
        anexo = []
        for s, (r0, r1) in self.HOJAS_ANEXO_MDC.items():
            a_, b_ = A.get(s, {}), B.get(s, {})
            for r in range(r0, r1 + 1):
                x, y = a_.get(f'H{r}'), b_.get(f'H{r}')
                if num(x) and num(y) and distinto(x, y):
                    anexo.append([s, r, b_.get(f'D{r}'), b_.get(f'E{r}'), x, y, (y / x - 1) if x else None])
        tot = [[k, A.get(k.split('!')[0], {}).get(k.split('!')[1]), B.get(k.split('!')[0], {}).get(k.split('!')[1])]
               for k in ('PRICING!H27', 'DASHBOARD!D20')]
        return {'celdas': total, 'por_hoja': sorted(por_hoja, key=lambda x: -x[1])[:20], 'anexo': anexo, 'totales': tot}

    def _tiempos(self):
        return self._load_json(os.path.join('.cache', 'tiempos_recalculo.json'), {})

    def _workers(self, n, motor):
        """Procesos en paralelo: LibreOffice según los núcleos del PC; Excel, dos instancias."""
        if motor == 'Excel':
            return max(1, min(n, 2))
        cpu = os.cpu_count() or 4
        return max(1, min(n, cpu - 1 if cpu > 2 else cpu, 6))

    def cancelar_recalc(self):
        """Detiene el recálculo en curso (los MdC ya listos no se guardan: se vuelve a pedir con todo junto)."""
        job = self.recalc_job
        if not job.running:
            return False
        job.cancelar = True
        for p in list(job.procs):
            self._matar(p)
        return True

    @staticmethod
    def _matar(proc):
        """Termina el proceso y sus hijos (soffice lanza soffice.bin)."""
        try:
            if os.name == 'nt':
                subprocess.run(['taskkill', '/F', '/T', '/PID', str(proc.pid)], capture_output=True, timeout=20)
            else:
                import signal
                os.killpg(proc.pid, signal.SIGKILL)
        except Exception:  # noqa: BLE001
            try:
                proc.kill()
            except Exception:  # noqa: BLE001
                pass

    def _recalc_lo(self, soffice, path, out, procs=None, cancelado=lambda: False):
        """Recalcula path con LibreOffice (perfil propio, sin interfaz) y deja el resultado en out."""
        procs = procs if procs is not None else []
        prof = tempfile.mkdtemp(prefix='mdc_lo_')
        try:
            os.makedirs(os.path.join(prof, 'user'), exist_ok=True)
            with open(os.path.join(prof, 'user', 'registrymodifications.xcu'), 'w', encoding='utf-8') as fh:
                fh.write('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
                         'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                         '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>'
                         '</oor:items>')
            prof_url = 'file:///' + prof.replace('\\', '/').lstrip('/')
            entrada = path                        # copia compatible: 'Hoja'!#REF! -> #REF! (como Excel)
            os.makedirs(os.path.join(prof, 'entrada'), exist_ok=True)
            comp = os.path.join(prof, 'entrada', os.path.basename(path))
            if xlsx_io.compat_libreoffice(xlsx_io.ruta_larga(path), comp):
                entrada = comp
            elif len(os.path.abspath(path)) > 200:      # LibreOffice tampoco quiere rutas muy largas
                shutil.copyfile(xlsx_io.ruta_larga(path), comp)
                entrada = comp
            lo_out = os.path.join(prof, 'salida')
            os.makedirs(lo_out, exist_ok=True)
            proc = subprocess.Popen([soffice, f'-env:UserInstallation={prof_url}', '--headless', '--norestore',
                                     '--convert-to', 'xlsx', '--outdir', lo_out, entrada],
                                    stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
                                    **({'start_new_session': True} if os.name != 'nt' else {}))
            procs.append(proc)
            try:
                _, err = proc.communicate(timeout=1800)
            except subprocess.TimeoutExpired:
                self._matar(proc)
                raise
            finally:
                procs.remove(proc)
            if cancelado():
                raise RuntimeError('cancelado')
            hecho = os.path.join(lo_out, os.path.splitext(os.path.basename(entrada))[0] + '.xlsx')
            if proc.returncode != 0 or not os.path.exists(hecho):
                raise RuntimeError((err or b'').decode('utf-8', 'replace')[-300:] or f'código {proc.returncode}')
            shutil.move(hecho, xlsx_io.ruta_larga(out))
        finally:
            shutil.rmtree(prof, ignore_errors=True)

    def _recalc(self, v, workers=None, solo=None, base=None, despues=None):
        """Recalcula los archivos de la versión con LibreOffice (varios procesos en paralelo) o Excel.
        solo: recalcular solo esos códigos; base: rutas ya válidas para el resto."""
        from concurrent.futures import ThreadPoolExecutor
        job = self.recalc_job
        items = [(c, p) for c, p in v['files'].items() if not solo or c in solo]
        soffice = self.soffice_path()
        motor = 'LibreOffice' if soffice else 'Excel'
        workers = workers or self._workers(len(items), motor)
        tiempos = self._tiempos()
        defecto = 150 if soffice else 240
        job.running, job.error, job.done, job.total = True, None, 0, len(items)
        job.t0, job.fase, job.motor, job.workers, job.cancelar, job.procs = time.time(), 'recalculando', motor, workers, False, []
        job.items = {c: {'estado': 'espera', 'esperado': tiempos.get(f'{motor}:{c}', defecto)} for c, _ in items}
        outdir = os.path.join(v['dir'], '_recalculado')
        os.makedirs(outdir, exist_ok=True)
        done, errors = {}, []
        local = threading.local()
        excels = []

        def one(item):
            code, path = item
            it = job.items[code]
            if job.cancelar:
                it['estado'] = 'error'
                return
            it['estado'], it['ini'] = 'calculando', time.time()
            try:
                sub = os.path.join(outdir, code)
                os.makedirs(xlsx_io.ruta_larga(sub), exist_ok=True)
                out = os.path.join(sub, os.path.basename(path))
                if not soffice:                           # sin LibreOffice: Excel por COM (Windows)
                    if getattr(local, 'xl', None) is None:
                        import pythoncom
                        pythoncom.CoInitialize()
                        local.xl = self._excel_app()
                        excels.append(local.xl)
                    self._recalc_excel(path, out, local.xl)
                else:
                    self._recalc_lo(soffice, path, out, job.procs, lambda: job.cancelar)
                it['estado'] = 'leyendo'
                self._store_values(out)
                done[code] = out
                it['seg'] = round(time.time() - it['ini'])
                it['estado'] = 'listo'
            except Exception as e:
                it['estado'] = 'error'
                if not job.cancelar:
                    errors.append(f'{code}: {type(e).__name__}: {e}')
            finally:
                job.done += 1
                job.msg = f'Recalculando {", ".join(c for c, _ in items)} con {motor} ({job.done}/{job.total} listos)'

        job.msg = f'Recalculando {", ".join(c for c, _ in items)} con {motor} (0/{job.total} listos)'
        try:
            with ThreadPoolExecutor(max_workers=workers) as ex:
                list(ex.map(one, items))
            for xl in excels:
                try:
                    xl.Quit()
                except Exception:  # noqa: BLE001
                    pass
            if job.cancelar:
                job.msg = 'Cancelado'
                return
            # lo aprendido: cuánto tarda cada MdC (para el porcentaje y el tiempo restante de la próxima vez)
            for c, it in job.items.items():
                if it['estado'] == 'listo' and it.get('seg'):
                    k = f'{motor}:{c}'
                    tiempos[k] = round(.5 * tiempos[k] + .5 * it['seg'], 1) if k in tiempos else it['seg']
            try:
                self._save_json(os.path.join('.cache', 'tiempos_recalculo.json'), tiempos)
            except OSError:
                pass
            with self.lock:
                v['recalc'] = {**(base or {}), **done}
                self._simcache = {}
                v['recalc_ts'] = now_iso()
                self._save_json('versiones.json', self.versions)
                self._raw_mem = OrderedDict((k, x) for k, x in self._raw_mem.items() if k[0] != 'vals')
                self._unified.clear()
            if despues and not errors:
                job.fase = 'comparando'
                despues()
            job.msg = 'Listo'
            if errors:
                job.error = '; '.join(errors)
        finally:
            job.running = False
            job.fase = ''

    # ------------------------------------------------------------------ diferencias de una hoja
    def diff_list(self, sheet, active, limit=3000):
        u = self.unified(sheet)
        out = []
        for a in sorted(u['diff'], key=lambda z: (split_addr(z)[1], ci(split_addr(z)[0]))):
            row = u['cells'][a]
            rl, cl = self.labels(sheet, a, active)
            out.append({'addr': a, 'row_label': rl, 'col_label': cl,
                        'contents': [x[0]['array'] if isinstance(x[0], dict) else x[0] for x in row],
                        'values': [x[1] for x in row]})
            if len(out) >= limit:
                break
        return out
