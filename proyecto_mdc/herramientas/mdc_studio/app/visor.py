"""Panel derecho de la vista MdC: abrir otro libro al lado (el Anexo 7, el Dimensionado u otra versión).

- Los MdC del proyecto se leen de la grilla (mismo índice). Este módulo atiende los libros que NO son MdC del libro:
  el Anexo 7, el Dimensionado y los subidos «para comparar».
- El Anexo se puede trabajar aquí: cada celda editada queda en `anexo_ediciones.json` (reversible) y «Guardar»
  escribe una copia con edición quirúrgica del XML (no se pierden formatos ni validaciones). Opcionalmente la copia
  pasa a ser el Anexo base del proyecto (el anterior va a _retirados/; nada se borra).
- «Abrir en Excel» abre el archivo en el Excel del equipo donde corre la app (Windows / macOS / Linux con xdg-open).
"""
import datetime
import os
import shutil
import subprocess
import sys
import threading

from . import archivos as AR
from . import xlsx_io
from .model import is_formula, parse_input

EDIT_JSON = 'anexo_ediciones.json'
CADENA_JSON = 'anexo_cadena.json'        # fees que la app rehízo por un deflactor editado (no se fijan)
MANUAL_JSON = 'anexo_manual.json'        # celdas del Anexo fijadas a mano: la actualización por bloque no las pisa
HOJAS_PRECIO = {'02_Servicios', '03_Bloques', '04_Combinaciones', '05_Integral'}
CADENA = (('I', 'J'), ('K', 'L'), ('M', 'N'), ('O', 'P'))   # fee siguiente = fee anterior × (1 − deflactor)


def _ts():
    return datetime.datetime.now().strftime('%Y%m%d_%H%M%S')


class Visor:
    def __init__(self, ws):
        self.ws = ws
        self.cache = {}          # ruta -> (mtime, datos de read_workbook)
        self.lock = threading.Lock()

    # ------------------------------------------------------------------ qué libros se pueden abrir al lado
    def libros(self):
        lst = AR.listar(self.ws)
        out = []
        for a in lst['archivos']:
            if a['tipo'] in ('anexo', 'dimensionado', 'otro'):
                out.append({'id': 'mdc:' + a['file'], 'file': a['file'], 'tipo': a['tipo'], 'editable': a['tipo'] == 'anexo'})
        for a in lst.get('comparar', []):
            if a['tipo'] != 'ilegible':
                out.append({'id': 'cmp:' + a['file'], 'file': a['file'], 'tipo': a['tipo'], 'editable': False,
                            'escenario': a.get('escenario')})
        ed = self._ediciones()
        for x in out:
            x['ediciones'] = sum(len(v) for v in ed.get(x['file'], {}).values()) if x['editable'] else 0
        return out

    def ruta(self, fid):
        from .comparar import ruta
        return ruta(self.ws, fid)

    def _datos(self, path):
        mt = os.path.getmtime(path)
        with self.lock:
            c = self.cache.get(path)
            if c and c[0] == mt:
                return c[1]
        d = xlsx_io.read_workbook(path)
        with self.lock:
            self.cache[path] = (mt, d)
        return d

    # ------------------------------------------------------------------ lectura
    def hojas(self, fid):
        path = self.ruta(fid)
        d = self._datos(path)
        ed = self._ediciones().get(os.path.basename(path), {}) if fid.startswith('mdc:') else {}
        return [{'sheet': s, 'max_row': max(v['max_row'], 1), 'max_col': max(v['max_col'], 1), 'state': v['state'],
                 'n_edit': len(ed.get(s, {}))} for s, v in d.items()]

    def bloque(self, fid, sheet, r0, r1, c0, c1):
        from openpyxl.utils import column_index_from_string as ci
        from .xlsx_io import split_addr
        path = self.ruta(fid)
        d = self._datos(path)
        if sheet not in d:
            raise ValueError('Hoja no encontrada')
        ed = self._ediciones().get(os.path.basename(path), {}).get(sheet, {}) if fid.startswith('mdc:') else {}
        man = self.manuales(os.path.basename(path)).get(sheet, {}) if fid.startswith('mdc:') else {}
        out = []
        cells = dict(d[sheet]['cells'])
        for a, content in ed.items():
            cells[a] = [content, cells.get(a, [None, None])[1]]
        for a, (content, value) in cells.items():
            col, r = split_addr(a)
            c = ci(col)
            if r0 <= r <= r1 and c0 <= c <= c1:
                editado = a in ed
                if editado and not is_formula(content):
                    value = content
                shown = content['array'] if isinstance(content, dict) else content
                out.append([r, c, shown, value, (1 if editado else 0) | (2 if is_formula(content) else 0)
                            | (4 if editado and is_formula(content) else 0) | (8 if a in man else 0)])
        return out

    def formato(self, fid, sheet):
        path = self.ruta(fid)
        mt = os.path.getmtime(path)
        key = ('fmt', path, sheet)
        with self.lock:
            c = self.cache.get(key)
            if c and c[0] == mt:
                return c[1]
        paths = xlsx_io.sheet_xml_paths(path)
        if sheet not in paths:
            raise ValueError('Hoja no encontrada')
        xk = ('xfs', path)
        with self.lock:
            xc = self.cache.get(xk)
        xfs = xc[1] if xc and xc[0] == mt else xlsx_io.estilos_libro(path)
        data = {'excel': xlsx_io.estilos_hoja(path, paths[sheet], xfs), 'comentarios': xlsx_io.comentarios_hoja(path, paths[sheet])}
        try:                                               # formato condicional con los valores guardados del archivo
            from . import condicional as CF
            data['excel'] = CF.superponer(data['excel'], CF.evaluar_archivo(path, paths[sheet], sheet, self._datos(path)))
        except Exception as err:                           # noqa: BLE001
            print('formato condicional:', sheet, err)
        with self.lock:
            self.cache[xk] = (mt, xfs)
            self.cache[key] = (mt, data)
        return data

    # ------------------------------------------------------------------ edición del Anexo
    def _ediciones(self):
        return self.ws._load_json(EDIT_JSON, {}) or {}

    def editar(self, fid, sheet, addr, texto):
        if not fid.startswith('mdc:'):
            raise ValueError('Solo se edita el Anexo del proyecto.')
        path = self.ruta(fid)
        if AR.clasificar(path)['tipo'] != 'anexo':
            raise ValueError('Solo el Anexo 7 se edita aquí; los MdC se editan en la grilla de la izquierda.')
        d = self._datos(path)
        if sheet not in d:
            raise ValueError('Hoja no encontrada')
        addr = addr.upper()
        orig = d[sheet]['cells'].get(addr, [None, None])[0]
        if isinstance(orig, dict):
            raise ValueError(f'{addr} es parte de una fórmula matricial; edítela en Excel.')
        content = parse_input(texto)
        ed = self._ediciones()
        hoja = ed.setdefault(os.path.basename(path), {}).setdefault(sheet, {})
        if content == orig:
            hoja.pop(addr, None)
        else:
            hoja[addr] = content
        cadena = self._cadena(d, sheet, addr, hoja)
        der = self.ws._load_json(CADENA_JSON, {}) or {}          # fees rehechos (no se fijan: los escribió la app)
        dh = set(der.setdefault(os.path.basename(path), {}).get(sheet, [])) - {addr}
        dh |= set(cadena)
        der[os.path.basename(path)][sheet] = sorted(dh & set(hoja))
        self.ws._save_json(CADENA_JSON, der)
        self.ws._save_json(EDIT_JSON, ed)
        return {'ok': True, 'ediciones': sum(len(v) for v in ed.get(os.path.basename(path), {}).values()), 'cadena': cadena}

    @staticmethod
    def _cadena(d, sheet, addr, hoja_ed):
        """Si se editó el Fee A1 (H) o un deflactor (I, K, M, O) de una línea de precios, rehace los fees siguientes
        (J = H·(1−I), L = J·(1−K), N = L·(1−M), P = N·(1−O)); en el Anexo son valores y no se recalculan solos."""
        import re
        m = re.fullmatch(r'([A-Z]+)(\d+)', addr)
        if sheet not in HOJAS_PRECIO or not m or m.group(1) not in 'HIKMO' or not (8 <= int(m.group(2)) <= 77):
            return []
        r = m.group(2)
        cells = d[sheet]['cells']
        val = lambda c: hoja_ed[c] if c in hoja_ed else (cells.get(c) or [None, None])[1]
        num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
        fee = val(f'H{r}')
        if not num(fee):
            return []
        hechos = []
        for dcol, fcol in CADENA:
            dv, fc = val(f'{dcol}{r}'), f'{fcol}{r}'
            if not num(dv) or is_formula((cells.get(fc) or [None])[0]):
                break
            fee = fee * (1 - dv)
            if not num(val(fc)) or abs(val(fc) - fee) > 1e-9 * max(1, abs(fee)):
                hoja_ed[fc] = fee
                hechos.append(fc)
        return hechos

    def manuales(self, nombre=None):
        m = self.ws._load_json(MANUAL_JSON, {}) or {}
        return m.get(nombre, {}) if nombre else m

    def descartar(self, fid):
        path = self.ruta(fid)
        ed = self._ediciones()
        ed.pop(os.path.basename(path), None)
        self.ws._save_json(EDIT_JSON, ed)
        der = self.ws._load_json(CADENA_JSON, {}) or {}
        der.pop(os.path.basename(path), None)
        self.ws._save_json(CADENA_JSON, der)
        return {'ok': True}

    def guardar(self, fid, reemplazar=False):
        """Escribe una copia del Anexo con las ediciones. reemplazar=True: la copia pasa a ser el Anexo base."""
        path = self.ruta(fid)
        nombre = os.path.basename(path)
        ed = self._ediciones().get(nombre, {})
        if not any(ed.values()):
            raise ValueError('No hay ediciones para guardar.')
        d = self._datos(path)
        translated = {s: {a: e[0] for a, e in d[s]['cells'].items() if is_formula(e[0])} for s in ed}
        outdir = os.path.join(self.ws.out_dir, f'anexo_editado_{_ts()}')
        os.makedirs(outdir, exist_ok=True)
        dst = os.path.join(outdir, nombre)
        xlsx_io.write_package(path, dst, {s: dict(v) for s, v in ed.items() if v}, translated)
        res = {'ok': True, 'salida': dst, 'celdas': sum(len(v) for v in ed.values()), 'reemplazado': False}
        if reemplazar:
            man = self.ws._load_json(MANUAL_JSON, {}) or {}       # quedan fijadas a mano las que escribió el usuario
            der = (self.ws._load_json(CADENA_JSON, {}) or {}).get(nombre, {})
            for s_, celdas in ed.items():
                man.setdefault(nombre, {}).setdefault(s_, {}).update(
                    {a: (None if isinstance(v, dict) else v) for a, v in celdas.items() if a not in der.get(s_, [])})
            self.ws._save_json(MANUAL_JSON, man)
            lote = _ts()
            rdir = os.path.join(self.ws.orig_dir, AR.RETIRADOS, lote)
            os.makedirs(rdir, exist_ok=True)
            shutil.move(path, os.path.join(rdir, nombre))
            shutil.copy2(dst, path)
            res.update(reemplazado=True, lote=lote)
        todas = self._ediciones()
        todas.pop(nombre, None)
        self.ws._save_json(EDIT_JSON, todas)
        der = self.ws._load_json(CADENA_JSON, {}) or {}
        der.pop(nombre, None)
        self.ws._save_json(CADENA_JSON, der)
        return res


def abrir_en_excel(path):
    """Abre el archivo con la aplicación predeterminada del equipo (Excel en Windows). -> mensaje."""
    if os.name == 'nt':
        os.startfile(path)                                    # noqa: S606 (archivo del proyecto, ruta validada)
        return 'Abierto en Excel'
    if sys.platform == 'darwin':
        subprocess.Popen(['open', path])
        return 'Abierto con la aplicación predeterminada'
    if shutil.which('xdg-open') and os.environ.get('DISPLAY'):
        subprocess.Popen(['xdg-open', path])
        return 'Abierto con la aplicación predeterminada'
    raise RuntimeError('Este equipo no tiene una aplicación de escritorio para abrir el archivo '
                       '(la app corre en un servidor). Use «Descargar».')
