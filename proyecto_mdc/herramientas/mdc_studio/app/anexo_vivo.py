"""Anexo 7 vivo: el Anexo del proyecto se actualiza por bloque, en el mismo archivo.

Cada bloque del Anexo sale de un solo MdC (02 ← IND, 03 ← BLQ, 04 ← B12 / B13 / B23, 05 ← T123). Se compara lo que
tiene el Anexo con los valores VIGENTES de su MdC (los de la grilla: última versión recalculada, o el precio simulado
exacto si solo cambió el margen) y se actualizan solo los bloques distintos:
- celdas H:P del bloque (Fee A1, deflactores y fees A2..A5);
- con el bloque del IND, también 08_Dotacion!G (FTE propuesto, solo filas sin F) y las fórmulas de la columna G.
Un MdC con cambios que aún no se recalculan (p. ej. un sueldo sin recálculo) queda «pendiente»: su bloque no se toca
hasta que se recalcule. Antes de escribir se guarda una copia del Anexo anterior en originales/_retirados/<fecha>/.
"""
import datetime
import os
import re
import shutil
import sys

import openpyxl

from . import archivos as AR
from . import xlsx_io
from .visor import confirmar_anexo

HERR = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
if HERR not in sys.path:
    sys.path.insert(0, HERR)
import generar_anexo7 as GA  # noqa: E402

COLS = 'HIJKLMNOP'
MARGEN = re.compile(r'C(9|1[0-8])|D6')
ALIAS = {'IND': 'Indep', 'BLQ': 'Bloques', 'B12': 'EU+Can', 'B13': 'EU+Inf', 'B23': 'Can+Inf', 'T123': 'Integral'}
TOL = 1e-9
DESHACER_JSON = 'anexo_deshacer.json'   # ediciones de MdC pasadas al Anexo, por id (para deshacer)


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _igual(a, b):
    if _num(a) and _num(b):
        return abs(a - b) <= TOL * max(1, abs(a))
    return a == b or (a in (None, '') and b in (None, ''))


class AnexoVivo:
    def __init__(self, ws):
        self.ws = ws
        if not os.path.exists(ws._p(DESHACER_JSON)):          # antes compartía anexo_ediciones.json con el visor
            viejo = ws._load_json('anexo_ediciones.json', {}) or {}
            mover = {k: v for k, v in viejo.items() if isinstance(v, dict) and 'antes' in v}
            if mover:
                ws._save_json(DESHACER_JSON, mover)
                ws._save_json('anexo_ediciones.json', {k: v for k, v in viejo.items() if k not in mover})

    def ruta(self):
        lst = AR.listar(self.ws)
        if not lst['anexos']:
            raise ValueError('Suba el Anexo 7 del proyecto en Archivos.')
        return os.path.join(self.ws.orig_dir, lst['anexos'][0])

    # ------------------------------------------------------------------ valores vigentes del MdC
    def _vigente(self, code, sheet, addr):
        ws = self.ws
        i = ws.codes.index(code)
        row = ws.unified(sheet)['cells'].get(addr)
        return row[i][1] if row else None

    def _situacion(self, code):
        """'al_dia' (sin cambios pendientes), 'simulado' (solo margen, precio exacto) o 'pendiente'."""
        ws = self.ws
        v = ws.latest_recalc()
        inc = set(v['entries']) if v else set()
        pend = [(s, a) for (c, s, a), (_, eid) in ws.overlay.items() if c == code and eid not in inc and ws.es_pendiente(c, s, a, eid)]
        if code in ws.codigos_pendientes() and not pend:
            pend = [('?', '?')]                       # cambios deshechos sin recalcular
        if not pend:
            return 'al_dia', 0
        if all(s == 'DASHBOARD' and MARGEN.fullmatch(a) for s, a in pend):
            return 'simulado', len(pend)
        return 'pendiente', len(pend)

    # ------------------------------------------------------------------ estado por bloque
    def estado(self):
        ws = self.ws
        path = self.ruta()
        wv = openpyxl.load_workbook(path, data_only=True)
        wf = openpyxl.load_workbook(path)
        bloques = []
        for code, (_p, hoja, r0, r1) in GA.MDC.items():
            b = {'code': code, 'alias': ALIAS[code], 'hoja': hoja, 'filas': f'{r0}-{r1}', 'celdas': 0, 'lineas': [],
                 'situacion': None, 'pendientes': 0, 'error': None, 'manuales': self._n_manuales(code)}
            if code not in ws.codes:
                b['error'] = 'falta el MdC'
                bloques.append(b)
                continue
            b['situacion'], b['pendientes'] = self._situacion(code)
            dif = self._diferencias(code, hoja, r0, r1, wv, wf)
            if isinstance(dif, str):
                b['error'] = dif
            else:
                b['celdas'] = len(dif)
                filas = {}
                for (h, a, antes, nuevo) in dif:
                    if a[0] == 'H' and h == hoja:
                        r = int(a[1:])
                        filas[r] = [r, wv[hoja][f'D{r}'].value, antes, nuevo,
                                    (nuevo / antes - 1) if _num(antes) and _num(nuevo) and antes else None]
                b['lineas'] = sorted(filas.values())
            bloques.append(b)
        return {'anexo': os.path.basename(path), 'fecha': datetime.datetime.fromtimestamp(os.path.getmtime(path)).isoformat(timespec='seconds'),
                'bloques': bloques, 'historial': (ws._load_json('anexo_historial.json', []) or [])[-10:][::-1]}

    def _manuales(self):
        return (self.ws._load_json('anexo_manual.json', {}) or {}).get(os.path.basename(self.ruta()), {})

    def _n_manuales(self, code):
        _p, hoja, r0, r1 = GA.MDC[code]
        man = self._manuales()
        n = sum(1 for a in man.get(hoja, {}) if a[0] in COLS and r0 <= int(a[1:]) <= r1)
        if code == 'IND':
            n += len(man.get('08_Dotacion', {}))
        return n

    def liberar(self, code):
        """Las celdas fijadas a mano de ese bloque vuelven a salir del MdC en la próxima actualización."""
        _p, hoja, r0, r1 = GA.MDC[code]
        todo = self.ws._load_json('anexo_manual.json', {}) or {}
        man = todo.get(os.path.basename(self.ruta()), {})
        antes = sum(len(v) for v in man.values())
        man[hoja] = {a: v for a, v in man.get(hoja, {}).items() if not (a[0] in COLS and r0 <= int(a[1:]) <= r1)}
        if code == 'IND':
            man.pop('08_Dotacion', None)
        self.ws._save_json('anexo_manual.json', todo)
        return {'ok': True, 'liberadas': antes - sum(len(v) for v in man.values())}

    def _diferencias(self, code, hoja, r0, r1, wv, wf):
        """[(hoja, celda, valor en el Anexo, valor vigente)] del bloque; texto si las filas no calzan.
        Las celdas fijadas a mano no se cuentan (la actualización no las pisa)."""
        out = []
        man = self._manuales()
        for r in range(r0, r1 + 1):
            a_id, d_id = wv[hoja][f'A{r}'].value, wv[hoja][f'D{r}'].value
            m_a, m_d = self._vigente(code, hoja, f'A{r}'), self._vigente(code, hoja, f'D{r}')
            if (a_id, d_id) != (m_a, m_d):
                return f'fila {r}: el Anexo tiene {a_id}/{d_id} y el MdC {m_a}/{m_d}'
            fij = man.get(hoja, {})
            efectivo, rehacer = {}, False                      # valores que debe tener la fila
            for col in COLS:
                cel = f'{col}{r}'
                if cel in fij:
                    efectivo[col] = fij[cel]
                    rehacer = rehacer or col in 'HIKMO'
                elif rehacer and col in 'JLNP':               # aguas abajo de un fee/deflactor fijado: se rehace
                    prev, dfl = efectivo.get(chr(ord(col) - 2)), efectivo.get(chr(ord(col) - 1))
                    efectivo[col] = prev * (1 - dfl) if _num(prev) and _num(dfl) else self._vigente(code, hoja, cel)
                else:
                    efectivo[col] = self._vigente(code, hoja, cel)
            for col in COLS:
                cel = f'{col}{r}'
                if cel in fij:
                    continue                                   # fijada a mano
                if isinstance(wf[hoja][cel].value, str) and str(wf[hoja][cel].value).startswith('='):
                    continue                                   # el Anexo tiene fórmula: no se pisa
                nuevo = efectivo[col]
                if nuevo is None or not _num(nuevo):
                    continue
                antes = wv[hoja][cel].value
                if not _igual(antes, nuevo):
                    out.append((hoja, cel, antes, nuevo))
        if code == 'IND':                                       # dotación desde el Independiente
            dot = wf['08_Dotacion']
            fte = {self._vigente('IND', '02_Servicios', f'D{r}'): self._vigente('IND', '02_Servicios', f'G{r}') for r in range(8, 43)}
            for r in range(8, dot.max_row + 1):
                rid = dot[f'A{r}'].value
                if not rid or dot[f'F{r}'].value is not None or f'G{r}' in man.get('08_Dotacion', {}):
                    continue
                m, g = fte.get(rid), dot[f'G{r}'].value
                if _num(m) and (not _num(g) or abs(round(m, 6) - g) > 1e-6):
                    nuevo = round(m, 6)
                    out.append(('08_Dotacion', f'G{r}', g, int(nuevo) if nuevo == int(nuevo) else nuevo))
        return out

    # ------------------------------------------------------------------ actualizar
    def actualizar(self, codes=None, incluir_simulados=True):
        """Escribe en el Anexo del proyecto los bloques que cambiaron (o solo los de codes)."""
        ws = self.ws
        confirmar_anexo(ws)                                   # lo editado a mano queda fijado antes de comparar
        est = self.estado()
        path = self.ruta()
        wv = openpyxl.load_workbook(path, data_only=True)
        wf = openpyxl.load_workbook(path)
        edits, hechos, omitidos = {}, [], []
        for b in est['bloques']:
            if codes and b['code'] not in codes:
                continue
            if b['error'] or not b['celdas']:
                continue
            if b['situacion'] == 'pendiente' or (b['situacion'] == 'simulado' and not incluir_simulados):
                omitidos.append({'code': b['code'], 'motivo': 'cambios sin recalcular'})
                continue
            _p, hoja, r0, r1 = GA.MDC[b['code']]
            for (h, a, _antes, nuevo) in self._diferencias(b['code'], hoja, r0, r1, wv, wf):
                edits.setdefault(h, {})[a] = nuevo
            hechos.append({'code': b['code'], 'celdas': b['celdas'], 'lineas': len(b['lineas']), 'situacion': b['situacion']})
        if not edits:
            return {'ok': True, 'hechos': [], 'omitidos': omitidos, 'mensaje': 'El Anexo ya está al día con sus MdC.'}
        # fórmulas de la columna G que alguien pisó con un número (se restauran)
        dot = wf['08_Dotacion']
        fila_dot = {dot[f'A{r}'].value: r for r in range(8, dot.max_row + 1) if dot[f'A{r}'].value}
        for hoja in GA.HOJAS_PRECIO:
            sh = wf[hoja]
            for r in range(8, sh.max_row + 1):
                rid, g = sh[f'D{r}'].value, sh[f'G{r}'].value
                if rid in fila_dot and g is not None and not (isinstance(g, str) and g.startswith('=')):
                    fr = fila_dot[rid]
                    edits.setdefault(hoja, {})[f'G{r}'] = f'=IF(\'08_Dotacion\'!H{fr}="","",\'08_Dotacion\'!H{fr})'
        lote = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        rdir = os.path.join(ws.orig_dir, AR.RETIRADOS, lote)
        os.makedirs(rdir, exist_ok=True)
        shutil.copy2(path, os.path.join(rdir, os.path.basename(path)))   # copia de seguridad
        tmp = path + '.actualizando'
        xlsx_io.write_package(path, tmp, edits, {})
        os.replace(tmp, path)
        hist = ws._load_json('anexo_historial.json', []) or []
        hist.append({'fecha': lote, 'bloques': [h['code'] for h in hechos], 'celdas': sum(len(v) for v in edits.values()),
                     'respaldo': f'_retirados/{lote}/{os.path.basename(path)}'})
        ws._save_json('anexo_historial.json', hist[-50:])
        return {'ok': True, 'hechos': hechos, 'omitidos': omitidos, 'respaldo': lote,
                'celdas': sum(len(v) for v in edits.values())}

    def auto(self):
        return (self.ws._load_json('config_app.json', {}) or {}).get('anexo_auto', False)

    # ------------------------------------------------------------------ «Editar en: Anexo»: la edición pasa al Anexo
    @staticmethod
    def _en_bloque(code, hoja, addr):
        """(hoja, fila, columna) si la celda de ese MdC es una del Anexo (H:P de su bloque); si no, None."""
        if code not in GA.MDC:
            return None
        _p, h, r0, r1 = GA.MDC[code]
        m = re.fullmatch(r'([A-Z]+)(\d+)', addr or '')
        if not m or hoja != h or len(m.group(1)) != 1 or m.group(1) not in COLS or not r0 <= int(m.group(2)) <= r1:
            return None
        return h, int(m.group(2)), m.group(1)

    def aplicar_edicion(self, entrada):
        """Pasa al Anexo del proyecto, al instante, una edición del registro hecha con «Editar en: Anexo».
        Solo las celdas H:P del bloque de cada MdC (misma hoja y fila: 02 ← IND, 03 ← BLQ, 04 ← B12/B13/B23,
        05 ← T123). Un número va tal cual y rehace los fees siguientes de la fila (J = H·(1−I), L = J·(1−K),
        N = L·(1−M), P = N·(1−O)), como hace el Anexo. Una fórmula no se puede copiar al Anexo (no tiene las hojas
        del MdC): se devuelve en «al_recalcular» y pasa con su valor cuando ese MdC se recalcula.
        Queda anotado por id de edición para deshacerlo y rehacerlo junto con el MdC."""
        confirmar_anexo(self.ws)
        path = self.ruta()
        wf = openpyxl.load_workbook(path)
        wv = openpyxl.load_workbook(path, data_only=True)
        por_fila, omitidas, al_recalcular = {}, [], set()
        for c in entrada['cells']:
            pos = self._en_bloque(c['code'], c['sheet'], c['addr'])
            if pos is None:
                continue
            h, r, col = pos
            v = c['after']
            if isinstance(wf[h][c['addr']].value, str) and wf[h][c['addr']].value.startswith('='):
                omitidas.append([c['code'], f'{h}!{c["addr"]}', 'en el Anexo es una fórmula'])
            elif _num(v):
                por_fila.setdefault((h, r), {})[col] = v
            elif isinstance(v, str) and v.startswith('='):
                al_recalcular.add(c['code'])
                omitidas.append([c['code'], f'{h}!{c["addr"]}', 'es una fórmula: pasa al recalcular'])
            else:
                omitidas.append([c['code'], f'{h}!{c["addr"]}', 'vacía o texto: no se pasa'])
        edits, antes, lineas = {}, {}, []
        for (h, r), cambios in sorted(por_fila.items()):
            fila = {col: wv[h][f'{col}{r}'].value for col in COLS}
            h0, cambio = fila['H'], False
            for col in COLS:
                cel = f'{col}{r}'
                if isinstance(wf[h][cel].value, str) and wf[h][cel].value.startswith('='):
                    continue
                if col in cambios:
                    nuevo = cambios[col]
                elif cambio and col in 'JLNP':                 # aguas abajo de lo editado: se rehace
                    prev, dfl = fila[chr(ord(col) - 2)], fila[chr(ord(col) - 1)]
                    if not (_num(prev) and _num(dfl)):
                        continue
                    nuevo = prev * (1 - dfl)
                else:
                    continue
                if not _igual(fila[col], nuevo):
                    antes.setdefault(h, {})[cel] = fila[col]
                    edits.setdefault(h, {})[cel] = nuevo
                    fila[col], cambio = nuevo, True
            if cambio:
                lineas.append([h, r, wv[h][f'D{r}'].value, h0, fila['H']])
        if edits:
            self._escribir(path, edits, f'edición {entrada.get("label") or entrada.get("id") or ""}'.strip(),
                           sorted({c['code'] for c in entrada['cells'] if self._en_bloque(c['code'], c['sheet'], c['addr'])}))
            if entrada.get('id'):                             # sin id: el MdC no cambió, no hay qué deshacer allí
                reg = self.ws._load_json(DESHACER_JSON, {}) or {}
                reg[entrada['id']] = {'anexo': os.path.basename(path), 'antes': antes, 'despues': edits}
                self.ws._save_json(DESHACER_JSON, dict(list(reg.items())[-500:]))
        return {'celdas': sum(len(v) for v in edits.values()), 'lineas': lineas, 'omitidas': omitidas,
                'al_recalcular': sorted(al_recalcular)}

    def deshacer_edicion(self, eid, rehacer=False):
        """Al deshacer (o rehacer) una edición del MdC que se pasó al Anexo, el Anexo vuelve a como estaba (o a la
        edición). Solo las celdas que nadie tocó después; las demás se informan."""
        reg = self.ws._load_json(DESHACER_JSON, {}) or {}
        e = reg.get(eid)
        if not e:
            return None
        confirmar_anexo(self.ws)
        path = self.ruta()
        if os.path.basename(path) != e['anexo']:
            return {'celdas': 0, 'aviso': 'el Anexo del proyecto cambió: no se tocó'}
        de, a = (e['antes'], e['despues']) if rehacer else (e['despues'], e['antes'])
        wv = openpyxl.load_workbook(path, data_only=True)
        edits, tocadas = {}, []
        for h, celdas in a.items():
            for cel, v in celdas.items():
                if _igual(wv[h][cel].value, de[h][cel]):
                    edits.setdefault(h, {})[cel] = v
                else:
                    tocadas.append(f'{h}!{cel}')
        if edits:
            self._escribir(path, edits, ('rehacer ' if rehacer else 'deshacer ') + eid, [])
        return {'celdas': sum(len(v) for v in edits.values()), 'tocadas_despues': tocadas}

    def _escribir(self, path, edits, motivo, bloques):
        """Escribe en el Anexo (XML, sin tocar formato) con copia de seguridad en _retirados/<fecha>/."""
        lote = base = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        k = 2
        while os.path.exists(os.path.join(self.ws.orig_dir, AR.RETIRADOS, lote, os.path.basename(path))):
            lote, k = f'{base}_{k}', k + 1                    # dos escrituras en el mismo segundo
        rdir = os.path.join(self.ws.orig_dir, AR.RETIRADOS, lote)
        os.makedirs(rdir, exist_ok=True)
        shutil.copy2(path, os.path.join(rdir, os.path.basename(path)))
        tmp = path + '.actualizando'
        xlsx_io.write_package(path, tmp, edits, {})
        os.replace(tmp, path)
        hist = self.ws._load_json('anexo_historial.json', []) or []
        hist.append({'fecha': lote, 'bloques': bloques, 'celdas': sum(len(v) for v in edits.values()),
                     'motivo': motivo, 'respaldo': f'_retirados/{lote}/{os.path.basename(path)}'})
        self.ws._save_json('anexo_historial.json', hist[-50:])
