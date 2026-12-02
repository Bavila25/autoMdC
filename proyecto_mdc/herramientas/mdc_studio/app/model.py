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
import uuid
from collections import OrderedDict

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

from . import xlsx_io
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

DEFAULT_INDICATORS = [
    {'label': 'Margen (input real: DASHBOARD!C9, lo heredan C10:C18)', 'sheet': 'DASHBOARD', 'cell': 'C9', 'fmt': 'pct'},
    {'label': 'Margen ponderado resultante', 'sheet': 'DASHBOARD', 'cell': 'C20', 'fmt': 'pct'},
    {'label': 'Precio total contrato (5 años, PEN)', 'sheet': 'PRICING', 'cell': 'H27', 'fmt': 'num'},
    {'label': 'Precio por año (PEN)', 'sheet': 'PRICING', 'cell': 'G27', 'fmt': 'num'},
    {'label': 'Precio mensual (PEN)', 'sheet': 'PRICING', 'cell': 'F27', 'fmt': 'num'},
    {'label': 'Precio / mes / FTE (PEN)', 'sheet': 'PRICING', 'cell': 'H30', 'fmt': 'num'},
    {'label': 'Precio total GU (PEN)', 'sheet': 'PRICING', 'cell': 'H35', 'fmt': 'num'},
    {'label': 'Precio total DIC (PEN)', 'sheet': 'PRICING', 'cell': 'H34', 'fmt': 'num'},
    {'label': 'Precio total CIBER (PEN)', 'sheet': 'PRICING', 'cell': 'H36', 'fmt': 'num'},
    {'label': 'FTE inicial (suma Dimensionamiento)', 'sheet': 'Dimensionamiento', 'cell': 'F80', 'fmt': 'num'},
    {'label': 'Horas/año Perú (COUNTRY DATA)', 'sheet': 'COUNTRY DATA', 'cell': 'C12', 'fmt': 'num'},
    {'label': 'Horas para la tasa (CALCULA_TASA3)', 'sheet': 'CALCULA_TASA3', 'cell': 'AE15', 'fmt': 'num'},
]
DEFAULT_TARIFFS = {'sheet': '02_Servicios', 'first_row': 8, 'last_row': 42,
                   'id_col': 'D', 'label_col': 'E', 'value_col': 'H',
                   'title': 'Fee unitario A1 (PEN) por perfil · 02_Servicios'}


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


def canon(v):
    """Forma canónica para comparar contenidos entre MdC."""
    if isinstance(v, dict):
        return ('ARR', v.get('array'))
    if isinstance(v, str) and v.startswith('='):
        v2 = re.sub(r'\[\d+\]', '', v).replace("'", '')
        try:
            return float(v2[1:])
        except ValueError:
            return v2
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    return v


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

    def as_dict(self):
        return {'name': self.name, 'done': self.done, 'total': self.total, 'msg': self.msg,
                'running': self.running, 'error': self.error}


class Workspace:
    def __init__(self, root):
        self.root = os.path.abspath(root)
        self.orig_dir = os.path.join(self.root, 'originales')
        self.out_dir = os.path.join(self.root, 'salida')
        self.cache_dir = os.path.join(self.root, '.cache')
        for d in (self.orig_dir, self.out_dir, self.cache_dir):
            os.makedirs(d, exist_ok=True)
        self.lock = threading.RLock()
        self.index_job = Job('indexado')
        self.recalc_job = Job('recalculo')
        self.mdcs, self.others = [], []
        self.meta = {}           # hoja -> metadatos
        self.base_diff = {}      # hoja -> set(addr) con diferencias en los originales
        self.matrix = {}         # (a,b) -> n celdas distintas
        self._unified = OrderedDict()
        self._raw_mem = OrderedDict()
        self.journal = self._load_json('journal.json', [])
        if any(c['code'] == 'IND_MG25' for e in self.journal for c in e['cells']):
            for e in self.journal:
                for c in e['cells']:
                    if c['code'] == 'IND_MG25':
                        c['code'] = 'IND'
            self._save_json('journal.json', self.journal)
        self.versions = self._load_json('versiones.json', [])
        self.indicators = self._load_json('indicadores.json', None)
        if self.indicators is None:
            self.indicators = {'indicadores': DEFAULT_INDICATORS, 'tarifas': DEFAULT_TARIFFS}
            self._save_json('indicadores.json', self.indicators)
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
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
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
        t = threading.Thread(target=self._index, daemon=True)
        t.start()

    def _cache_path(self, h, kind):
        d = os.path.join(self.cache_dir, h)
        os.makedirs(d, exist_ok=True)
        return os.path.join(d, kind + '.pkl')

    def _book_index(self, m):
        key = ('idx', m['code'])
        if key not in self._raw_mem:
            with open(self._cache_path(m['hash'], 'indice'), 'rb') as fh:
                self._raw_mem[key] = pickle.load(fh)
        return self._raw_mem[key]

    def _sheet(self, m, sheet):
        """Celdas {addr: [contenido, valor]} de una hoja de un MdC (caché en disco, LRU en memoria)."""
        idx = self._book_index(m)
        if sheet not in idx:
            return None
        key = ('hoja', m['code'], sheet)
        if key in self._raw_mem:
            self._raw_mem.move_to_end(key)
            return self._raw_mem[key]
        with open(self._cache_path(m['hash'], 'h%03d' % idx[sheet]['n']), 'rb') as fh:
            data = pickle.load(fh)
        self._raw_mem[key] = data
        n_sheets = sum(1 for k in self._raw_mem if k[0] == 'hoja')
        while n_sheets > 60:
            for k in list(self._raw_mem):
                if k[0] == 'hoja':
                    del self._raw_mem[k]; break
            n_sheets -= 1
        return data

    def _index(self):
        job = self.index_job
        job.running, job.error, job.done, job.total = True, None, 0, len(self.mdcs) + 1
        try:
            for m in self.mdcs:
                job.msg = f'Leyendo {m["code"]} ({m["file"]})'
                m['hash'] = md5(m['path'])
                cp = self._cache_path(m['hash'], 'indice')
                if not os.path.exists(cp):
                    data = xlsx_io.read_workbook(m['path'])
                    paths = xlsx_io.sheet_xml_paths(m['path'])
                    index = OrderedDict()
                    for n, (s, d) in enumerate(data.items()):
                        try:
                            widths = xlsx_io.column_widths(m['path'], paths[s])
                        except Exception:
                            widths = {}
                        index[s] = {'n': n, 'max_row': d['max_row'], 'max_col': d['max_col'],
                                    'state': d['state'], 'widths': widths}
                        with open(self._cache_path(m['hash'], 'h%03d' % n), 'wb') as fh:
                            pickle.dump(d['cells'], fh, protocol=pickle.HIGHEST_PROTOCOL)
                    with open(cp, 'wb') as fh:
                        pickle.dump(index, fh, protocol=pickle.HIGHEST_PROTOCOL)
                    del data
                job.done += 1
            job.msg = 'Comparando MdC'
            self._build_meta()
            job.done += 1
            job.msg = 'Listo'
        except Exception as e:  # pragma: no cover
            import traceback; traceback.print_exc()
            job.error = str(e)
        finally:
            job.running = False

    def _build_meta(self):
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
                cs = [canon(r[a][0]) if a in r else None for r in raws]
                if len(set(cs)) > 1:
                    diff.add(a)
                    for i in range(n):
                        for j in range(i + 1, n):
                            if cs[i] != cs[j]:
                                matrix[(self.codes[i], self.codes[j])] += 1
                                matrix[(self.codes[j], self.codes[i])] += 1
            base_diff[s] = diff
            sheets[s]['cells'] = len(addrs)
        with self.lock:
            self.meta, self.base_diff, self.matrix = sheets, base_diff, matrix
            self._unified.clear()

    @property
    def ready(self):
        return bool(self.meta) and not self.index_job.running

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

    def _values_override(self, code, sheet):
        """Valores recalculados de la última versión recalculada (si existe)."""
        v = self.latest_recalc()
        if not v or code not in v['recalc']:
            return None, None
        path = v['recalc'][code]
        key = ('vals', path, sheet)
        if key not in self._raw_mem:
            d = path + '.valores'
            idx_p = os.path.join(d, 'indice.json')
            if not os.path.exists(idx_p):
                self._store_values(path)
            with open(idx_p, encoding='utf-8') as fh:
                idx = json.load(fh)
            data = {}
            if sheet in idx:
                with open(os.path.join(d, idx[sheet]), 'rb') as fh:
                    data = pickle.load(fh)
            self._raw_mem[key] = data
        return self._raw_mem[key], set(v['entries'])

    @staticmethod
    def _store_values(path):
        data = xlsx_io.read_values(path)
        d = path + '.valores'
        os.makedirs(d, exist_ok=True)
        idx = {}
        for n, (s, vals) in enumerate(data.items()):
            idx[s] = 'h%03d.pkl' % n
            with open(os.path.join(d, idx[s]), 'wb') as fh:
                pickle.dump(vals, fh, protocol=pickle.HIGHEST_PROTOCOL)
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
            with open(cp, 'rb') as fh:
                data = pickle.load(fh)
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
                with open(cp, 'wb') as fh:
                    pickle.dump(data, fh, protocol=pickle.HIGHEST_PROTOCOL)
        self._raw_mem[key] = data
        return data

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
                    row[i][1] = vals.get(a) if vals is not None else v
                if vals is not None:
                    for a, v in vals.items():
                        row = cells.get(a)
                        if row is None:
                            row = cells[a] = [[None, None, 0] for _ in range(n)]
                        row[i][1] = v
            idx = {c: i for i, c in enumerate(self.codes)}
            for a in self._edited_sheets.get(sheet, ()):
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
                    _, included = self._values_override(code, sheet)
                    if included is None or eid not in included:
                        row[i][2] |= 2
                        row[i][1] = None if is_formula(content) else content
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
            present = set(self.meta.get(sheet, {}).get('present', []))
            for ch in changes:
                code, addr = ch['code'], ch['addr'].upper()
                if code not in present:
                    continue
                if not re.fullmatch(r'[A-Z]{1,3}\d+', addr):
                    raise ValueError(f'Celda inválida: {addr}')
                cur = self.overlay.get((code, sheet, addr))
                before = cur[0] if cur else self.original_content(code, sheet, addr)
                if isinstance(before, dict):
                    raise ValueError(f'{addr} es parte de una fórmula matricial; edítela en Excel.')
                after = ch['content']
                if canon(before) == canon(after) and is_formula(before) == is_formula(after):
                    continue
                cells.append({'code': code, 'sheet': sheet, 'addr': addr, 'before': before, 'after': after})
            if not cells:
                return None
            entry = {'id': uuid.uuid4().hex[:8], 'ts': now_iso(), 'label': label, 'cells': cells}
            self.journal.append(entry)
            self._save_json('journal.json', self.journal)
            self._rebuild_overlay()
            return entry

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
            if canon(content) == canon(self.original_content(code, s, a)):
                continue
            out[code]['celdas'] += 1
            if eid not in saved:
                out[code]['sin_guardar'] += 1
        return out

    def journal_rows(self):
        rows = []
        for e in self.journal:
            for c in e['cells']:
                rows.append([e['ts'], e['id'], e.get('label', ''), c['code'], c['sheet'], c['addr'],
                             '' if c['before'] is None else str(c['before']),
                             '' if c['after'] is None else str(c['after'])])
        return rows

    def journal_csv(self):
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=';')
        w.writerow(['fecha', 'id_cambio', 'descripcion', 'mdc', 'hoja', 'celda', 'antes', 'despues'])
        w.writerows(self.journal_rows())
        return buf.getvalue()

    # ------------------------------------------------------------------ guardar versión
    def save_version(self, note=''):
        with self.lock:
            vid = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
            vdir = os.path.join(self.out_dir, vid)
            os.makedirs(vdir, exist_ok=True)
            files = {}
            for m in self.mdcs:
                edits = {}
                for (code, s, a), (content, _) in self.overlay.items():
                    if code != m['code']:
                        continue
                    if canon(content) == canon(self.original_content(code, s, a)):
                        continue
                    edits.setdefault(s, {})[a] = content
                dst = os.path.join(vdir, m['file'])
                if not edits:
                    shutil.copy2(m['path'], dst)
                else:
                    translated = {}
                    for s in edits:
                        d = self._sheet(m, s) or {}
                        translated[s] = {a: e[0] for a, e in d.items() if is_formula(e[0])}
                    xlsx_io.write_package(m['path'], dst, edits, translated)
                files[m['code']] = dst
            with open(os.path.join(vdir, 'registro_cambios.csv'), 'w', encoding='utf-8-sig', newline='') as fh:
                fh.write(self.journal_csv())
            v = {'id': vid, 'ts': now_iso(), 'dir': vdir, 'note': note, 'files': files,
                 'entries': [e['id'] for e in self.journal], 'recalc': None}
            self.versions.append(v)
            self._save_json('versiones.json', self.versions)
            return v

    # ------------------------------------------------------------------ recálculo con LibreOffice
    @staticmethod
    def soffice_path():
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

    def start_recalc(self, vid=None):
        v = next((x for x in self.versions if x['id'] == vid), None) if vid else (self.versions[-1] if self.versions else None)
        if v is None:
            raise ValueError('Primero guarde una versión.')
        if not self.soffice_path():
            raise ValueError('No se encontró LibreOffice (soffice). Instálelo para recalcular desde la app, '
                             'o abra los archivos de la versión en Excel (se recalculan al abrir).')
        threading.Thread(target=self._recalc, args=(v,), daemon=True).start()

    def _recalc(self, v, workers=3):
        """Recalcula los archivos de la versión con LibreOffice (varios procesos en paralelo)."""
        from concurrent.futures import ThreadPoolExecutor
        job = self.recalc_job
        job.running, job.error, job.done, job.total = True, None, 0, len(v['files'])
        soffice = self.soffice_path()
        outdir = os.path.join(v['dir'], '_recalculado')
        os.makedirs(outdir, exist_ok=True)
        done, errors = {}, []

        def one(item):
            code, path = item
            prof = tempfile.mkdtemp(prefix='mdc_lo_')
            try:
                os.makedirs(os.path.join(prof, 'user'), exist_ok=True)
                with open(os.path.join(prof, 'user', 'registrymodifications.xcu'), 'w', encoding='utf-8') as fh:
                    fh.write('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
                             'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                             '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>'
                             '</oor:items>')
                prof_url = 'file:///' + prof.replace('\\', '/').lstrip('/')
                sub = os.path.join(outdir, code)
                os.makedirs(sub, exist_ok=True)
                subprocess.run([soffice, f'-env:UserInstallation={prof_url}', '--headless', '--norestore',
                                '--convert-to', 'xlsx', '--outdir', sub, path],
                               check=True, timeout=1800, capture_output=True)
                out = os.path.join(sub, os.path.basename(path))
                self._store_values(out)
                done[code] = out
            except Exception as e:
                errors.append(f'{code}: {type(e).__name__}: {e}')
            finally:
                shutil.rmtree(prof, ignore_errors=True)
                job.done += 1
                job.msg = f'Recalculando con LibreOffice ({job.done}/{job.total} listos)'

        job.msg = f'Recalculando con LibreOffice (0/{job.total} listos, {workers} en paralelo)'
        try:
            with ThreadPoolExecutor(max_workers=workers) as ex:
                list(ex.map(one, list(v['files'].items())))
            with self.lock:
                v['recalc'] = done
                v['recalc_ts'] = now_iso()
                self._save_json('versiones.json', self.versions)
                self._raw_mem = OrderedDict((k, x) for k, x in self._raw_mem.items() if k[0] != 'vals')
                self._unified.clear()
            job.msg = 'Listo'
            if errors:
                job.error = '; '.join(errors)
        finally:
            job.running = False

    # ------------------------------------------------------------------ panel de observabilidad
    def value_at(self, sheet, addr):
        if sheet not in self.meta:
            return [None] * len(self.codes), [False] * len(self.codes)
        row = self.unified(sheet)['cells'].get(addr)
        if not row:
            return [None] * len(self.codes), [False] * len(self.codes)
        return [x[1] for x in row], [bool(x[2] & 2) for x in row]

    def panel(self):
        ind = []
        for it in self.indicators.get('indicadores', []):
            vals, stale = self.value_at(it['sheet'], it['cell'])
            ind.append({**it, 'values': vals, 'stale': stale})
        t = self.indicators.get('tarifas') or DEFAULT_TARIFFS
        tar = []
        if t['sheet'] in self.meta:
            for r in range(t['first_row'], t['last_row'] + 1):
                ids, _ = self.value_at(t['sheet'], f"{t['id_col']}{r}")
                lab, _ = self.value_at(t['sheet'], f"{t['label_col']}{r}")
                vals, stale = self.value_at(t['sheet'], f"{t['value_col']}{r}")
                key = next((x for x in ids if x), None)
                if key is None and not any(isinstance(x, (int, float)) for x in vals):
                    continue
                tar.append({'row': r, 'id': key, 'label': next((x for x in lab if x), ''),
                            'values': vals, 'stale': stale})
        sheets = []
        for s, meta in self.meta.items():
            n_diff = len(self.unified(s)['diff']) if s in self._edited_sheets else len(self.base_diff.get(s, ()))
            sheets.append({'sheet': s, 'n_diff': n_diff, 'cells': meta.get('cells', 0),
                           'n_edit': len(self._edited_sheets.get(s, ())), 'present': meta['present'],
                           'state': meta['state']})
        matrix = [[self.matrix.get((a, b), 0) for b in self.codes] for a in self.codes]
        return {'indicadores': ind, 'tarifas': {'title': t.get('title', ''), 'sheet': t['sheet'], 'col': t['value_col'], 'rows': tar},
                'hojas': sheets, 'matriz': matrix, 'pendientes': self.pending_by_code(),
                'hallazgos': self.findings(), 'versiones': self.versions[-10:]}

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

    # ------------------------------------------------------------------ hallazgos automáticos
    def findings(self):
        out = []
        if 'Dimensionamiento' not in self.meta:
            return out
        ref = None
        for m in self.mdcs:
            c = self.original_content(m['code'], 'Dimensionamiento', 'Q3')
            if is_formula(c) and 'LS' in c:
                ref = m['code']; break
        for m in self.mdcs:
            c = self.original_content(m['code'], 'Dimensionamiento', 'M3')
            cur = self.overlay.get((m['code'], 'Dimensionamiento', 'M3'))
            if is_formula(c) and 'LS' in c and ref:
                fixed = cur is not None and not is_formula(cur[0])
                out.append({'id': f'desplazado:{m["code"]}', 'code': m['code'], 'nivel': 'alto',
                            'titulo': f'{m["code"]}: Dimensionamiento desplazado 4 columnas',
                            'detalle': ('A las filas 3-79 les faltan las columnas M:P (Bandas TH, P.A., Validación, '
                                        'Comentario): la tasa quedó en M:N y los meses empiezan en O en vez de S. '
                                        'El resto del modelo lee Q/R como tasa y V como Mes 1, así que este MdC '
                                        'calcula con la curva de FTE corrida 4 meses y sin rampa de transición.'),
                            'accion': None if fixed else {'tipo': 'realinear', 'code': m['code'], 'ref': ref,
                                                          'texto': f'Crear cambios para realinear {m["code"]} (usa etiquetas de {ref})'},
                            'estado': 'corrección registrada' if fixed else 'pendiente'})
        # supuestos de horas distintos
        for sheet, addr, lab in (('COUNTRY DATA', 'C12', 'Horas/año Perú (COUNTRY DATA!C12)'),
                                 ('CALCULA_TASA3', 'AE15', 'Horas para la tasa (CALCULA_TASA3!AE15)')):
            if sheet in self.meta:
                vals, _ = self.value_at(sheet, addr)
                distinct = {round(v, 4) for v in vals if isinstance(v, (int, float))}
                if len(distinct) > 1:
                    det = ', '.join(f'{c}={v:g}' for c, v in zip(self.codes, vals) if isinstance(v, (int, float)))
                    out.append({'id': f'horas:{sheet}', 'nivel': 'alto', 'titulo': f'Supuesto distinto: {lab}',
                                'detalle': f'Los MdC no usan las mismas horas: {det}. Esto mueve todas las tarifas.',
                                'accion': {'tipo': 'ir', 'sheet': sheet, 'addr': addr, 'texto': 'Ver celda'}})
        for s in ('04_Combinaciones', '05_Integral'):
            if s not in self.meta:
                continue
            for m in self.mdcs:
                cells = self._sheet(m, s) or {}
                h8 = cells.get('H8', [None])[0]
                if h8 is None:
                    out.append({'id': f'vacia:{s}:{m["code"]}', 'nivel': 'info', 'titulo': f'{m["code"]}: {s} sin fórmulas de precio',
                                'detalle': f'La hoja {s} de este MdC no tiene precios (no aplica a su escenario).', 'accion': None})
                elif is_formula(h8) and '$E15' in h8:
                    out.append({'id': f'vlookup:{s}:{m["code"]}', 'nivel': 'medio', 'titulo': f'{m["code"]}: {s} con BUSCARV desfasados',
                                'detalle': f'H8 busca $E15 en vez de $E8: devuelve #N/A o precios de otra fila.',
                                'accion': {'tipo': 'ir', 'sheet': s, 'addr': 'H8', 'texto': 'Ver celda'}})
        return out

    def fix_realign(self, code, ref):
        """Crea cambios que llevan Dimensionamiento!M3:CC79 del MdC 'code' al layout estándar."""
        raw = self._sheet(self.by_code(code), 'Dimensionamiento')
        refc = self._sheet(self.by_code(ref), 'Dimensionamiento')
        shift = 4

        def map_col(c):
            i = ci(c)
            return c if i <= ci('L') else (gl(i + shift) if i <= ci('BY') else c)

        def remap(f):
            tok = Tokenizer(f); out = []
            for t in tok.items:
                v = t.value
                if t.type == 'OPERAND' and t.subtype == 'RANGE' and '!' not in v:
                    v = re.sub(r'(\$?)([A-Z]{1,3})(\$?)(\d+)', lambda mm: mm.group(1) + map_col(mm.group(2)) + mm.group(3) + mm.group(4), v)
                out.append(v)
            return '=' + ''.join(out)

        target = {}
        for r in range(3, 80):
            for i in range(ci('M'), ci('CC') + 1):
                target[f'{gl(i)}{r}'] = None
            for i in range(ci('M'), ci('BY') + 1):
                c = gl(i)
                e = raw.get(f'{c}{r}')
                if e and e[0] is not None:
                    v = e[0]
                    target[f'{map_col(c)}{r}'] = remap(v) if is_formula(v) else v
            for c in 'MNOP':
                e = refc.get(f'{c}{r}')
                target[f'{c}{r}'] = e[0] if e else None
        changes = [{'code': code, 'addr': a, 'content': v} for a, v in target.items()
                   if canon(v) != canon(raw.get(a, [None])[0])]
        return self.edit('Dimensionamiento', changes, label=f'Realinear Dimensionamiento de {code} (+4 columnas)')
