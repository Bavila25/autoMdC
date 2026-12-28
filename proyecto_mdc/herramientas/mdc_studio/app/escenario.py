"""Escenarios del Simulador: palancas sobre los MdC (IPC, tasas, sueldos, FTE, horas, tipo de cambio, IA…).

- Se simulan con recálculo real (Excel, o LibreOffice si está instalado) sobre una copia aparte de cada MdC afectado:
  sus ediciones del registro más las del escenario. El proyecto no cambia hasta «Aplicar al registro».
- El margen no pasa por aquí: el navegador lo simula exacto e instantáneo, también encima de este resultado
  (precio = coste / (1 − margen − impuestos), así que vale para cualquier coste).
- Se agregan palancas de una celda en workspace/parametros.json: [{"id", "label", "sheet", "cells": ["C12"]}].
"""
import datetime
import os
import re
import shutil
import sys
import threading
import time

from . import metricas
from . import xlsx_io
from . import estructura as ESTR
from .model import is_formula
from .sim import Simulador
from .vinculos import preparar as preparar_vinculos

HERR = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))
if HERR not in sys.path:
    sys.path.insert(0, HERR)
import revisar_libro as RL  # noqa: E402  (filas de cada LS en Dimensionamiento)
import estructura_integral as EI  # noqa: E402

# hojas que lee el simulador (Simulador.contexto)
HOJAS_SIM = ['DASHBOARD', 'CONFIGURATION', 'PRICING', 'INCOMES DETAIL', '02_Servicios', 'DATA INPUT',
             'CALCULA_TASA3', 'COUNTRY DATA']

PALANCAS = [
    {'id': 'ipc', 'grupo': 'IPC', 'label': 'IPC por año', 'tipo': 'valores', 'sheet': 'PARAMETERS',
     'cells': ['L229', 'M229', 'N229', 'O229', 'P229', 'Q229'], 'fmt': 'pct',
     'nota': 'PARAMETERS!L229:Q229. Vacío = no cambia ese año.'},
    {'id': 'tasas', 'grupo': 'Tasa', 'label': 'Tasas por banda', 'tipo': 'factor', 'sheet': 'INDRA RATES',
     'nota': 'Tarifa de cada banda (INDRA RATES, columna E desde la fila 40). Cada perfil toma la de su banda según el sueldo.'},
    {'id': 'sueldos', 'grupo': 'Sueldos', 'label': 'Sueldos', 'tipo': 'factor', 'sheet': 'Dimensionamiento', 'por_ls': True,
     'nota': 'Dimensionamiento, columna I (filas 3-79). Un sueldo mueve el precio si el perfil cambia de banda.'},
    {'id': 'fte', 'grupo': 'FTE', 'label': 'FTE', 'tipo': 'factor', 'sheet': 'Dimensionamiento', 'por_ls': True,
     'nota': 'Dimensionamiento: columnas F y H y la curva mensual S:CC (filas 3-79).'},
    {'id': 'horas_tasa', 'grupo': 'Horas', 'label': 'Horas para la tasa', 'tipo': 'valor', 'sheet': 'CALCULA_TASA3',
     'cells': ['AE15'], 'nota': 'CALCULA_TASA3!AE15; las ~221 horas escritas como valor fijo se re-enlazan a $AE$15.'},
    {'id': 'horas_mdc', 'grupo': 'Horas', 'label': 'Horas/año del MdC', 'tipo': 'valor', 'sheet': 'COUNTRY DATA',
     'cells': ['C12'], 'nota': 'COUNTRY DATA!C12'},
    {'id': 'tc', 'grupo': 'Otros', 'label': 'Tipo de cambio EUR/PEN', 'tipo': 'valor', 'sheet': 'DATA INPUT',
     'cells': ['D8'], 'nota': 'DATA INPUT!D8'},
    {'id': 'ia', 'grupo': 'Otros', 'label': 'Interruptor de IA', 'tipo': 'opcion', 'sheet': 'Costos Relacionados',
     'cells': ['D2'], 'nota': "'Costos Relacionados'!D2"},
    {'id': 'sec_he', 'grupo': 'Otros', 'label': 'Security año 5 · horas extra', 'tipo': 'valor',
     'sheet': 'Costos Relacionados', 'cells': ['P170'], 'nota': "'Costos Relacionados'!P170"},
    {'id': 'sec_mov', 'grupo': 'Otros', 'label': 'Security año 5 · movilidad', 'tipo': 'valor',
     'sheet': 'Costos Relacionados', 'cells': ['P171'], 'nota': "'Costos Relacionados'!P171"},
]
FILAS_DIM = range(3, 80)
FTE_COLS = [EI.ncol('F'), EI.ncol('H')] + list(range(EI.ncol('S'), EI.ncol('CC') + 1))   # FTE inicial, dotación y la curva


def _columnas_fte(ws, code, r):
    """Columnas de la fila r que mueve la palanca FTE en ese MdC. En el Integral, las del Indep llevadas a donde
    calzan en su Dimensionamiento (estructura medida); None si alguna no se pudo demostrar."""
    if code != 'T123':
        return set(FTE_COLS)
    est = ESTR.del_proyecto(ws)
    if est is None:
        return None
    out = set()
    for c in FTE_COLS:
        k = est.k(r, c)
        if k is None:
            return None
        out.add(c + k)
    return out


_REF_I = re.compile(r"(?<![A-Z$])\$?I\$?\d")           # una fórmula de sueldo que lee otra celda de la columna I


def _num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def _col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _ncol(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


class Escenarios:
    def __init__(self):
        self.lock = threading.Lock()
        self.job = {'running': False, 'fase': '', 'msg': '', 'error': None, 'resultado': None, 'items': {}}

    # ------------------------------------------------------------------ catálogo y valores actuales
    @staticmethod
    def catalogo(ws):
        out = [dict(p) for p in PALANCAS]
        ids = {p['id'] for p in out}
        for p in ws._load_json('parametros.json', None) or []:   # palancas propias de una celda
            if isinstance(p, dict) and p.get('id') not in ids and p.get('sheet') and p.get('cells') \
                    and p.get('tipo', 'celda') == 'celda':
                out.append({'id': p['id'], 'grupo': 'Otros', 'label': p.get('label', p['id']), 'tipo': 'valor',
                            'sheet': p['sheet'], 'cells': list(p['cells'][:1]), 'nota': p.get('nota', '')})
                ids.add(p['id'])
        return out

    def palancas(self, ws):
        sim = Simulador(ws)
        out = []
        for p in self.catalogo(ws):
            presentes = [c for c in ws.codes if c in ws.meta.get(p['sheet'], {}).get('present', [])]
            if not presentes:
                continue
            x = {**p, 'mdcs': presentes}
            if p['tipo'] != 'factor':
                vals = {}
                for c in presentes:
                    fila = []
                    for a in p['cells']:
                        cont = ws.contenido_actual(c, p['sheet'], a)
                        fila.append(cont if cont is not None and not is_formula(cont) else sim.base(c, p['sheet'], a))
                    vals[c] = fila
                x['valores'] = vals
                if p['tipo'] == 'opcion':
                    x['opciones'] = sorted({str(v[0]) for v in vals.values() if v and v[0] not in (None, '')})
            out.append(x)
        return out

    # ------------------------------------------------------------------ de las palancas a celdas
    @staticmethod
    def _contenidos(ws, code, sheet):
        m = ws.by_code(code)
        out = {a: e[0] for a, e in (ws._sheet(m, sheet) or {}).items()}
        for (c, s, a), (content, _) in ws.overlay.items():
            if c == code and s == sheet:
                out[a] = content
        return out

    def cambios(self, ws, code, esc):
        """Celdas que el escenario cambia en ese MdC: [{code, sheet, addr, content}]."""
        cat = {p['id']: p for p in self.catalogo(ws)}
        out = []
        for pid, cfg in (esc.get('palancas') or {}).items():
            p = cat.get(pid)
            if not p or not cfg or code not in ws.meta.get(p['sheet'], {}).get('present', []):
                continue
            hoja = p['sheet']
            put = lambda a, v: out.append({'code': code, 'sheet': hoja, 'addr': a, 'content': v})
            if p['tipo'] == 'factor':
                pct = cfg.get('pct')
                if pct in (None, '') or float(pct) == 0:
                    continue
                k = 1 + float(pct) / 100
                if not 0.1 <= k <= 6:
                    raise ValueError(f'{p["label"]}: el % está fuera de rango (−90 % a +500 %).')
                ls = {int(x) for x in cfg.get('ls') or []}
                cont = self._contenidos(ws, code, hoja)
                cols_fte, sin_calce = {}, set()
                for a, v in cont.items():
                    m = re.fullmatch(r'([A-Z]+)(\d+)', a)
                    col, r = m.group(1), int(m.group(2))
                    if pid == 'tasas':
                        if col == 'E' and r >= 40 and _num(v):
                            put(a, v * k)
                        continue
                    if r not in FILAS_DIM or (ls and RL.ls_de_fila(r) not in ls):
                        continue
                    if pid == 'sueldos' and col == 'I':
                        if _num(v):
                            put(a, v * k)
                        elif is_formula(v) and not _REF_I.search(v[1:]):
                            put(a, f'=({v[1:]})*{k!r}')
                    elif pid == 'fte' and _num(v):
                        if r not in cols_fte:
                            cols_fte[r] = _columnas_fte(ws, code, r)
                        if cols_fte[r] is None:
                            sin_calce.add(r)
                        elif _ncol(col) in cols_fte[r]:
                            put(a, v * k)
                if sin_calce:
                    raise ValueError(f'FTE en el Integral: no se pudo comprobar en qué columnas está la curva del '
                                     f'Dimensionamiento en {len(sin_calce)} fila(s) ({EI._rangos(sin_calce)}). No se '
                                     f'aplica para no escribir en columnas equivocadas; vea «Estructura del Integral» '
                                     f'en la vista Libro.')
            elif p['tipo'] == 'valores':
                for a, v in zip(p['cells'], cfg.get('valores') or []):
                    if v not in (None, ''):
                        put(a, float(v))
            else:
                v = cfg.get('valor')
                if v in (None, ''):
                    continue
                if p['tipo'] == 'opcion':
                    put(p['cells'][0], str(v))
                    continue
                v = float(v)
                put(p['cells'][0], v)
                if pid == 'horas_tasa':                     # las horas fijas iguales a AE15 se re-enlazan a $AE$15
                    cont = self._contenidos(ws, code, hoja)
                    viejo = cont.get('AE15')
                    if _num(cont.get('AP6')):
                        put('AP6', v)
                    for a, c in cont.items():
                        m = re.fullmatch(r'AE(\d+)', a)
                        if m and int(m.group(1)) > 15 and _num(c) and _num(viejo) and abs(c - viejo) < 1e-9:
                            put(a, '=$AE$15')
        return out

    def describir(self, ws, esc):
        cat = {p['id']: p for p in self.catalogo(ws)}
        partes = []
        for pid, cfg in (esc.get('palancas') or {}).items():
            p = cat.get(pid)
            if not p or not cfg:
                continue
            if p['tipo'] == 'factor' and cfg.get('pct') not in (None, '') and float(cfg['pct']):
                ls = cfg.get('ls') or []
                partes.append(f'{p["label"]} {float(cfg["pct"]):+g} %' + (f' (LS {", ".join(map(str, ls))})' if ls else ''))
            elif p['tipo'] == 'valores' and any(v not in (None, '') for v in cfg.get('valores') or []):
                partes.append(p['label'] + ' ' + ' / '.join('·' if v in (None, '') else f'{float(v):.2%}' for v in cfg['valores']))
            elif p['tipo'] in ('valor', 'opcion') and cfg.get('valor') not in (None, ''):
                partes.append(f'{p["label"]} = {cfg["valor"]}')
        return ' · '.join(partes)

    # ------------------------------------------------------------------ simular (recálculo aparte)
    def estado(self, ws=None):
        j = {k: v for k, v in self.job.items()}
        if j['running'] and j['items']:
            ahora = time.time()
            tot = sum(it['esperado'] for it in j['items'].values()) or 1
            hecho = sum(it['esperado'] if it['estado'] == 'listo'
                        else min(it['esperado'] * .95, ahora - it['ini']) if it.get('ini') else 0
                        for it in j['items'].values())
            j['pct'] = round(100 * hecho / tot, 1)
            j['eta'] = max(0, round(tot - hecho))
        return j

    def simular(self, ws, esc):
        codes = [c for c in esc.get('codes') or [] if c in ws.codes]
        if not codes:
            raise ValueError('Marque al menos un MdC en «Editar en».')
        cambios = {c: self.cambios(ws, c, esc) for c in codes}
        cambios = {c: x for c, x in cambios.items() if x}
        if not cambios:
            raise ValueError('El escenario no cambia nada en los MdC elegidos (¿palancas vacías?).')
        motor = 'LibreOffice' if ws.soffice_path() else ('Excel' if ws.excel_disponible() else None)
        if motor is None:
            raise ValueError('Para simular estas palancas hace falta Excel (Windows) o LibreOffice: el margen sí se '
                             'simula sin ellos.')
        with self.lock:
            if self.job['running']:
                raise RuntimeError('Ya hay una simulación en curso; espere a que termine.')
            tiempos = ws._tiempos()
            self.job = {'running': True, 'fase': 'preparando', 'msg': 'Preparando las copias…', 'error': None,
                        'resultado': None, 'motor': motor, 't0': time.time(),
                        'items': {c: {'estado': 'espera', 'esperado': tiempos.get(f'{motor}:{c}', 150 if motor == 'LibreOffice' else 240)}
                                  for c in cambios}}
        threading.Thread(target=metricas.tarea('Crear escenario nuevo', self._correr), args=(ws, esc, cambios, motor), daemon=True).start()

    def _correr(self, ws, esc, cambios, motor):
        from concurrent.futures import ThreadPoolExecutor
        j = self.job
        raiz = os.path.join(ws.cache_dir, 'escenario')
        shutil.rmtree(raiz, ignore_errors=True)
        os.makedirs(raiz, exist_ok=True)
        soffice = ws.soffice_path()
        local, excels, valores, errores = threading.local(), [], {}, []

        def uno(code):
            it = j['items'][code]
            it['estado'], it['ini'] = 'calculando', time.time()
            try:
                m = ws.by_code(code)
                edits = ws.ediciones(code)
                for ch in cambios[code]:
                    edits.setdefault(ch['sheet'], {})[ch['addr']] = ch['content']
                translated = {s: {a: e[0] for a, e in (ws._sheet(m, s) or {}).items() if is_formula(e[0])} for s in edits}
                d = os.path.join(raiz, code)
                os.makedirs(d, exist_ok=True)
                src, out = os.path.join(d, 'entrada.xlsx'), os.path.join(d, 'escenario.xlsx')
                edits, plan = preparar_vinculos(ws, code, m['path'], edits)
                xlsx_io.write_package(m['path'], src, edits, translated, plan)
                if motor == 'Excel':
                    if getattr(local, 'xl', None) is None:
                        import pythoncom
                        pythoncom.CoInitialize()
                        local.xl = ws._excel_app()
                        excels.append(local.xl)
                    ws._recalc_excel(src, out, local.xl)
                else:
                    ws._recalc_lo(soffice, src, out)
                it['estado'] = 'leyendo'
                valores[code] = xlsx_io.read_values(out, sheets=HOJAS_SIM)
                it['estado'], it['seg'] = 'listo', round(time.time() - it['ini'])
            except Exception as e:  # noqa: BLE001
                it['estado'] = 'error'
                errores.append(f'{code}: {type(e).__name__}: {e}')

        try:
            j['fase'], j['msg'] = 'recalculando', f'Recalculando {", ".join(cambios)} con {motor}'
            n = len(cambios)
            workers = max(1, min(n, 2)) if motor == 'Excel' else max(1, min(n, (os.cpu_count() or 4) - 1, 6))
            with ThreadPoolExecutor(max_workers=workers) as ex:
                list(ex.map(uno, list(cambios)))
            for xl in excels:
                try:
                    xl.Quit()
                except Exception:  # noqa: BLE001
                    pass
            if errores:
                raise RuntimeError('; '.join(errores))
            ctx = Simulador(ws).contexto(valores=valores)
            j['resultado'] = {'mdcs': ctx['mdcs'], 'escenario': esc, 'descripcion': self.describir(ws, esc),
                              'celdas': {c: len(x) for c, x in cambios.items()}, 'motor': motor,
                              'fecha': datetime.datetime.now().isoformat(timespec='seconds'),
                              'seg': round(time.time() - j['t0'])}
            j['fase'], j['msg'] = 'listo', 'Listo'
        except Exception as e:  # noqa: BLE001 (se muestra en el simulador)
            j['error'], j['fase'], j['msg'] = str(e), 'error', 'La simulación falló'
        finally:
            j['running'] = False
            shutil.rmtree(raiz, ignore_errors=True)

    # ------------------------------------------------------------------ aplicar al registro
    def aplicar(self, ws, esc):
        codes = [c for c in esc.get('codes') or [] if c in ws.codes]
        if not codes:
            raise ValueError('Marque al menos un MdC en «Editar en».')
        cambios = [ch for c in codes for ch in self.cambios(ws, c, esc)]
        if not cambios:
            raise ValueError('El escenario no cambia nada en los MdC elegidos.')
        return ws.edit(cambios[0]['sheet'], cambios, label='Escenario · ' + self.describir(ws, esc))
