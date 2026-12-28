"""Control de salida: qué revisar antes de entregar los MdC y el Anexo, separando lo que dejó la app de lo que ya venía.

Criterio del proyecto: la salida es el juego completo con la misma estructura que la entrada, y un problema que ya venía
en el archivo de entrada no es un problema de la salida (se informa aparte). Cada hallazgo tiene un nivel:
- bloqueo:      con esto la entrega no se puede dar por validada (p. ej. un error #… nuevo o un total que dejó de cuadrar);
- advertencia:  requiere una decisión (p. ej. una fórmula que quedó como valor fijo: puede ser a propósito);
- info:         situación conocida, sin problema nuevo (p. ej. errores que ya venían en el original).

Controles (todos sobre los valores vigentes: el recálculo de la app o, sin ediciones, los del original):
1. MdC sin recalcular: sus valores no están al día y el resto del control de ese MdC no es definitivo.
2. Errores de Excel (#REF!, #VALUE!, …) en todas las hojas: los nuevos frente a los del original, con la edición que
   los causó (se sigue la cadena de errores hasta el primero y se buscan ediciones en lo que ese primero lee).
3. Fórmulas que el registro dejó como valor fijo o borró.
4. Vínculos externos que agregó la app a archivos rotos o de otra versión; los que ya venían, aparte.
5. Totales: PRICING!H27 = Σ H16:H25 (las LS) y cada LS = Σ de sus 5 años en INCOMES DETAIL (D:H). Se cumplen en los
   MdC de la Ronda 3 (error ~1e-16); solo es problema si cuadraba en el original y ya no. Causa: una edición que cambió
   una fórmula (no un dato) en lo que suman los totales.
6. Anexo 7: cada bloque contra su MdC (la misma comparación de la vista Anexo 7).

El control solo lee. Las correcciones (corregir()) las pide el usuario, una por una, y quedan en el Registro:
reponer fórmulas, marcar «a propósito» (deja de avisar mientras la celda siga igual), apuntar vínculos al archivo del
proyecto, deshacer las ediciones que causaron un error o un descuadre, y actualizar el Anexo.
reporte_xlsx() escribe el resultado en un libro aparte (los MdC no cambian de estructura).
Nunca devuelve contenidos de celdas, solo direcciones y conteos.
"""
import datetime
import json
import re

from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL

from . import estructura  # noqa: F401  (deja herramientas/ en sys.path)
from . import vinculos as V
from .dependencias import referencias
from .model import is_formula
from .sim import Simulador
from .xlsx_io import ERRORS

import revisar_libro as RL  # noqa: E402  (herramientas/, puesto en sys.path por estructura)

TOL = 1e-9
MAX_CELDAS = 12                                            # direcciones de ejemplo por hallazgo
HIST_JSON = 'controles_salida.json'
ACEPT_JSON = 'control_aceptados.json'                      # {code: {'Hoja!A1': contenido marcado «a propósito»}}
NIVELES = ('bloqueo', 'advertencia', 'info')
ALIAS = {'IND': 'Indep', 'BLQ': 'Bloques', 'B12': 'EU+Can', 'B13': 'EU+Inf', 'B23': 'Can+Inf', 'T123': 'Integral'}
_NUM = re.compile(r'\[(\d+)\]')
_CELDA = re.compile(r'([A-Z]+)(\d+)')
MAX_RANGO = 400                                            # celdas de un rango que se recorren al buscar la causa
MAX_PASOS = 3000
_ORIGINAL = {}                                             # (código, hash del original) -> lo que ya traía (no cambia)


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _es_error(v):
    return isinstance(v, str) and v in ERRORS


def _al(code):
    return ALIAS.get(code, code)


def _ej(celdas):
    return sorted(celdas, key=_orden)[:MAX_CELDAS]


def _orden(ref):
    h, _, a = ref.rpartition('!')
    m = _CELDA.fullmatch(a)
    return (h, int(m.group(2)), len(m.group(1)), m.group(1)) if m else (h, 0, 0, a)


def _rc(a):
    m = _CELDA.fullmatch(a)
    return CI(m.group(1)), int(m.group(2))


def _clave(cont):
    return json.dumps(cont, default=str, sort_keys=True)


def _partir(ref):
    h, _, a = ref.rpartition('!')
    return h, a


class Control:
    def __init__(self, ws):
        self.ws = ws
        self.items = []
        self.sim = Simulador(ws)
        self.acept = ws._load_json(ACEPT_JSON, {}) or {}
        self.causas_de = {}                                # (tipo, code) -> {celdas editadas que lo causaron}
        self._eds = {}

    def add(self, nivel, tipo, titulo, code=None, celdas=(), n=None, detalle='', causas=None):
        celdas = list(celdas)
        x = {'nivel': nivel, 'tipo': tipo, 'mdc': code, 'alias': _al(code) if code else None,
             'titulo': titulo, 'detalle': detalle, 'n': len(celdas) if n is None else n,
             'celdas': _ej(celdas), '_todas': sorted(celdas, key=_orden)}
        if causas is not None:
            x['causas'], x['n_causas'] = _ej(causas), len(causas)
            self.causas_de.setdefault((tipo, code), set()).update(causas)
        self.items.append(x)

    # ------------------------------------------------------------------ valores
    def _hojas(self, code):
        return [s for s, i in self.ws.meta.items() if code in i.get('present', [])]

    def _orig(self, code, s):
        return self.ws._sheet(self.ws.by_code(code), s) or {}

    def _original(self, code):
        """Lo que ya traía el original: celdas con error por hoja y, de las fórmulas con vínculo, qué [n] lee cada una
        ({frozenset(n): cuántas}). Recorrer todas las hojas toma segundos; el original no cambia: se guarda por su hash."""
        m = self.ws.by_code(code)
        k = (code, m.get('hash') or m['path'])
        if k not in _ORIGINAL:
            errores, lee = {}, {}
            for s in self._hojas(code):
                e0 = set()
                for a, cv in self._orig(code, s).items():
                    v = cv[0]
                    if _es_error(cv[1]):
                        e0.add(a)
                    if isinstance(v, str) and v.startswith('=') and '[' in v:
                        ns = frozenset(int(x) for x in _NUM.findall(v))
                        if ns:
                            lee[ns] = lee.get(ns, 0) + 1
                errores[s] = e0
            if len(_ORIGINAL) > 40:
                _ORIGINAL.clear()
            _ORIGINAL[k] = {'errores': errores, 'lee': lee}
        return _ORIGINAL[k]

    # ------------------------------------------------------------------ ¿qué edición lo causó?
    def _ediciones(self, code):
        """{'Hoja!A1': (hoja, col, fila, ¿toca una fórmula?)} de lo que el registro cambió en ese MdC."""
        if code not in self._eds:
            d = {}
            for (c, s, a), (cont, _e) in self.ws.overlay.items():
                if c != code:
                    continue
                o = self.ws.original_content(c, s, a)
                if cont == o:
                    continue
                d[f'{s}!{a}'] = (s, *_rc(a), is_formula(o) or is_formula(cont) or isinstance(o, dict))
            self._eds[code] = d
        return self._eds[code]

    def _precedentes(self, code, ref):
        s, a = _partir(ref)
        cont = self.ws.contenido_actual(code, s, a)
        f = cont.get('array') if isinstance(cont, dict) else cont
        return referencias(f, s) if is_formula(f) else []

    def _cerca(self, code, raices, prof, solo_formulas):
        """Ediciones en las celdas dadas o en lo que leen, hasta `prof` niveles hacia atrás."""
        eds = self._ediciones(code)
        if not eds:
            return set()
        out, vistos, frente, pasos = set(), set(raices), list(raices), 0
        for d in range(prof + 1):
            sig = []
            for ref in frente:
                pasos += 1
                e = eds.get(ref)
                if e and (not solo_formulas or e[3]):
                    out.add(ref)
                    continue
                rangos = self._precedentes(code, ref)
                for k, (s, c, r, f) in eds.items():
                    if (not solo_formulas or f) and any(h == s and c0 <= c <= c1 and r0 <= r <= r1 for h, c0, r0, c1, r1 in rangos):
                        out.add(k)
                if d < prof and pasos < MAX_PASOS:
                    for h, c0, r0, c1, r1 in rangos:
                        if (c1 - c0 + 1) * (r1 - r0 + 1) > MAX_RANGO:
                            continue
                        for c in range(c0, c1 + 1):
                            for r in range(r0, r1 + 1):
                                x = f'{h}!{GL(c)}{r}'
                                if x not in vistos:
                                    vistos.add(x)
                                    sig.append(x)
            frente = sig
            if not frente:
                break
        return out

    def _raices_error(self, code, nuevos):
        """De los errores nuevos, los primeros de cada cadena: los que no leen otro error nuevo."""
        por_hoja = {}
        for ref in nuevos:
            s, a = _partir(ref)
            por_hoja.setdefault(s, {})[ref] = _rc(a)
        raices, vistos, cola, pasos = set(), set(nuevos), list(nuevos), 0
        while cola and pasos < MAX_PASOS:
            ref = cola.pop()
            pasos += 1
            prev = {x for h, c0, r0, c1, r1 in self._precedentes(code, ref)
                    for x, (c, r) in por_hoja.get(h, {}).items() if c0 <= c <= c1 and r0 <= r <= r1} - {ref}
            if not prev:
                raices.add(ref)
            for x in prev - vistos:
                vistos.add(x)
                cola.append(x)
        return raices or set(nuevos)

    # ------------------------------------------------------------------ 1-2. recálculo y errores
    def errores(self, code, pendiente):
        ws = self.ws
        if pendiente:
            self.add('bloqueo', 'sin_recalcular', f'{_al(code)}: tiene ediciones sin recalcular', code,
                     detalle='Sus valores no están al día: errores, totales y Anexo de este MdC no se pueden dar por '
                             'buenos. «Descargar» lo recalcula antes de armar el archivo y repite este control.')
        nuevos, previos = [], 0
        recalc = ws.recalc_vigente(code) is not None
        orig = self._original(code)['errores']
        for s in self._hojas(code):
            e0 = orig.get(s, set())
            previos += len(e0)
            if not recalc:
                continue                                   # sin recálculo propio: los valores son los del original
            vals, _ = ws._values_override(code, s)
            if vals is None:
                continue
            nuevos += [f'{s}!{a}' for a, v in vals.items() if _es_error(v) and a not in e0]
        if nuevos:
            try:
                causas = self._cerca(code, self._raices_error(code, nuevos), 1, False)
            except Exception:  # noqa: BLE001 (sin causa identificada, el hallazgo igual se informa)
                causas = set()
            self.add('bloqueo', 'errores', f'{_al(code)}: {len(nuevos)} celda(s) con error de Excel que no estaban en el original',
                     code, nuevos, causas=causas,
                     detalle='Aparecieron después de las ediciones y el recálculo (#REF!, #VALUE!, …).'
                             + ('' if causas else ' No se encontró la edición que los causa: revíselos con «¿Qué depende de esta celda?».'))
        if previos:
            self.add('info', 'errores_previos', f'{_al(code)}: {previos} celda(s) con error que ya venían en el original',
                     code, n=previos, detalle='No los dejó la app: no son un problema de la salida.')

    # ------------------------------------------------------------------ 3. fórmulas que pasaron a valor
    def _aceptada(self, code, ref, cont):
        return self.acept.get(code, {}).get(ref) == _clave(cont)

    def celdas_formulas(self, code):
        """-> (pasadas a valor, borradas, marcadas «a propósito»)"""
        ws = self.ws
        valor, borradas, acept = [], [], []
        for (c, s, a), (cont, _eid) in ws.overlay.items():
            if c != code or not is_formula(ws.original_content(c, s, a)) or is_formula(cont) or isinstance(cont, dict):
                continue
            ref = f'{s}!{a}'
            if self._aceptada(code, ref, cont):
                acept.append(ref)
            else:
                (borradas if cont in (None, '') else valor).append(ref)
        return valor, borradas, acept

    def formulas(self, code):
        valor, borradas, acept = self.celdas_formulas(code)
        if valor:
            self.add('advertencia', 'formula_a_valor', f'{_al(code)}: {len(valor)} fórmula(s) reemplazada(s) por un valor fijo',
                     code, valor, detalle='Ya no siguen a las celdas que leían. Si es a propósito, márquelas así y '
                                          'dejan de avisar; si no, repóngalas.')
        if borradas:
            self.add('advertencia', 'formula_borrada', f'{_al(code)}: {len(borradas)} fórmula(s) borrada(s)', code, borradas)
        return acept

    # ------------------------------------------------------------------ 4. vínculos
    def celdas_vinculos(self, code, actuales=None):
        """-> (leen un archivo roto o de otra versión, leen un archivo fuera del proyecto, marcadas «a propósito»)"""
        ws = self.ws
        actuales = actuales if actuales is not None else {m['file'] for m in ws.mdcs}
        tabla = V.tabla(ws.by_code(code)['path'])
        g = V.guardados(ws, code)
        nuevos, ajenos, acept = [], [], []
        for (c, s, a), (cont, _eid) in ws.overlay.items():
            if c != code or not (is_formula(cont) and '[' in cont):
                continue
            ref = f'{s}!{a}'
            for n in {int(x) for x in _NUM.findall(cont)}:
                info = g.get(n)
                if info and info.get('de') in ws.codes:
                    continue                                   # un MdC del proyecto: se escribe con su archivo de hoy
                archivo = (info or {}).get('archivo') or tabla.get(n, {}).get('archivo')
                clase = RL.clasificar(archivo or '', actuales)
                if clase in ('ROTO / irreconocible', 'MdC de OTRA versión'):
                    (acept if self._aceptada(code, ref, cont) else nuevos).append(ref)
                    break
                if clase.startswith('ajeno'):
                    ajenos.append(ref)
                    break
        return nuevos, ajenos, acept

    def vinculos(self, code, actuales):
        ws = self.ws
        nuevos, ajenos, acept = self.celdas_vinculos(code, actuales)
        if nuevos:
            self.add('advertencia', 'vinculo_nuevo', f'{_al(code)}: {len(nuevos)} fórmula(s) editada(s) leen un archivo roto o de otra versión',
                     code, nuevos, detalle='Con un archivo de otra ronda, el número puede ser el de esa ronda. «Apuntar al '
                                           'proyecto» las hace leer el MdC de este proyecto, si se reconoce cuál es.')
        if ajenos:
            self.add('info', 'vinculo_ajeno', f'{_al(code)}: {len(ajenos)} fórmula(s) editada(s) leen un archivo fuera del proyecto', code, ajenos)
        tabla = V.tabla(ws.by_code(code)['path'])
        malo = lambda archivo: RL.clasificar(archivo or '', actuales) in ('ROTO / irreconocible', 'MdC de OTRA versión')
        previos = {n for n, i in tabla.items() if malo(i.get('archivo'))}
        if previos:
            usos = sum(k for ns, k in self._original(code)['lee'].items() if ns & previos)
            if usos:
                self.add('info', 'vinculo_previo', f'{_al(code)}: {usos} fórmula(s) del original leen un archivo roto o de otra versión',
                         code, n=usos, detalle='Ya venían así. La vista Libro («¿Está consistente el libro?») los lista.')
        return acept

    # ------------------------------------------------------------------ 5. totales
    def totales(self, code):
        o = lambda s, a: (self._orig(code, s).get(a) or [None, None])[1]
        v = lambda s, a: self.sim.base(code, s, a)
        f = lambda x: x if _num(x) else 0.0
        descuadre = lambda a, b: abs(a - b) > TOL * max(1.0, abs(a), abs(b))
        ls = [f'PRICING!H{15 + i}' for i in range(1, 11)]
        reglas = [('PRICING!H27', 'el total del contrato no es la suma de las LS (PRICING H16:H25)', ['PRICING!H27', *ls],
                   lambda g: (f(g('PRICING', 'H27')), sum(f(g('PRICING', f'H{15 + i}')) for i in range(1, 11))))]
        for i in range(1, 11):
            reglas.append((f'PRICING!H{15 + i}', f'el total de la LS{i} no es la suma de sus 5 años (INCOMES DETAIL D:H)',
                           [f'PRICING!H{15 + i}', *(f'INCOMES DETAIL!{k}{12 + i}' for k in 'DEFGH')],
                           lambda g, i=i: (f(g('PRICING', f'H{15 + i}')),
                                           sum(f(g('INCOMES DETAIL', f'{k}{12 + i}')) for k in 'DEFGH'))))
        if 'PRICING' not in self._hojas(code) or 'INCOMES DETAIL' not in self._hojas(code):
            return
        previos = []
        for celda, texto, celdas, regla in reglas:
            if descuadre(*regla(o)):
                previos.append(celda)
            elif descuadre(*regla(v)):
                try:
                    causas = self._cerca(code, celdas, 2, True)
                except Exception:  # noqa: BLE001
                    causas = set()
                self.add('bloqueo', 'total', f'{_al(code)}: {texto}', code, [celda], causas=causas,
                         detalle='En el original sí cuadraba.' + ('' if causas else ' No se encontró una fórmula editada '
                                                                                   'en lo que suma: revise las ediciones de esas hojas.'))
        if previos:
            self.add('info', 'total_previo', f'{_al(code)}: {len(previos)} total(es) que ya no cuadraban en el original',
                     code, previos)

    # ------------------------------------------------------------------ 6. Anexo
    def anexo(self, codes):
        from . import archivos as AR
        from .anexo_vivo import AnexoVivo
        if not AR.listar(self.ws)['anexos']:
            self.add('info', 'sin_anexo', 'El proyecto no tiene Anexo 7: no se controla.')
            return
        est = AnexoVivo(self.ws).estado()
        for b in est['bloques']:
            if b['code'] not in codes:
                continue
            nombre = f'Anexo {b["hoja"]} ({b["alias"]}, filas {b["filas"]})'
            if b.get('error'):
                self.add('advertencia', 'anexo_estructura', f'{nombre}: {b["error"]}', b['code'],
                         detalle='Las filas del bloque no calzan con las del MdC: revise el Anexo antes de entregar.')
            elif b['celdas']:
                pend = b['situacion'] == 'pendiente'
                self.add('advertencia', 'anexo_pendiente' if pend else 'anexo_distinto',
                         f'{nombre}: {b["celdas"]} celda(s) distintas de su MdC' + (' (el MdC aún no se recalcula)' if pend else ''),
                         b['code'], [f'{b["hoja"]}!H{x[0]}' for x in b['lineas']], n=b['celdas'],
                         detalle='Se pone al día cuando el MdC se recalcule (la descarga lo hace).' if pend else
                                 '«Actualizar Anexo» las pone al día (deja copia de seguridad). Las fijadas a mano no cuentan.')
            if b.get('manuales'):
                self.add('info', 'anexo_manual', f'{nombre}: {b["manuales"]} celda(s) fijadas a mano', b['code'], n=b['manuales'])

    # ------------------------------------------------------------------ todo
    def correr(self, codes=None, con_anexo=True):
        ws = self.ws
        codes = [c for c in (codes or ws.codes) if c in ws.codes]
        pend = set(ws.codigos_pendientes())
        actuales = {m['file'] for m in ws.mdcs}
        for code in codes:
            acept = []
            for nombre, fn in (('errores', lambda: self.errores(code, code in pend)), ('fórmulas', lambda: self.formulas(code)),
                               ('vínculos', lambda: self.vinculos(code, actuales)), ('totales', lambda: self.totales(code))):
                try:
                    acept += fn() or []
                except Exception as e:  # noqa: BLE001 (un control que falla se informa, no tumba el resto)
                    self.add('advertencia', 'no_revisado', f'{_al(code)}: no se pudo revisar {nombre}', code, detalle=str(e)[:200])
            if acept:
                self.add('info', 'aceptadas', f'{_al(code)}: {len(acept)} celda(s) marcadas «a propósito»', code, acept,
                         detalle='No se avisan mientras sigan iguales. «Volver a avisar» quita la marca.')
        if 'IND' in codes and ws.ediciones('IND') and any(c != 'IND' and not ws.ediciones(c) for c in codes):
            self.add('info', 'siguen_al_indep', 'Los MdC sin ediciones salen igual a su entrada: sus vínculos al Indep '
                                                'toman los valores nuevos al abrirlos en Excel.')
        if con_anexo:
            try:
                self.anexo(codes)
            except ValueError as e:
                self.add('info', 'sin_anexo', str(e))
            except Exception as e:  # noqa: BLE001
                self.add('advertencia', 'no_revisado', 'No se pudo revisar el Anexo 7', detalle=str(e)[:200])
        orden = {n: i for i, n in enumerate(NIVELES)}
        self.items.sort(key=lambda x: (orden[x['nivel']], x['mdc'] or '', x['tipo']))
        cuenta = {n: sum(1 for x in self.items if x['nivel'] == n) for n in NIVELES}
        estado = 'bloqueado' if cuenta['bloqueo'] else 'con_advertencias' if cuenta['advertencia'] else 'validado'
        return {'fecha': datetime.datetime.now().isoformat(timespec='seconds'), 'mdcs': codes, 'estado': estado,
                'cuenta': cuenta, 'items': self.items, 'pendientes': sorted(pend & set(codes))}


def publico(r):
    """El resultado sin las listas completas de celdas (para la pantalla)."""
    return {**r, 'items': [{k: v for k, v in x.items() if not k.startswith('_')} for x in r['items']]}


def controlar(ws, codes=None, con_anexo=True, guardar=False, motivo='', completo=False):
    """Corre el control de salida. guardar: deja constancia en controles_salida.json (las últimas 30).
    completo: con todas las celdas de cada hallazgo ('_todas'), para el reporte."""
    r = Control(ws).correr(codes, con_anexo)
    if guardar:
        with ws.lock:
            hist = ws._load_json(HIST_JSON, []) or []
            hist.append({'fecha': r['fecha'], 'motivo': motivo, 'estado': r['estado'], 'cuenta': r['cuenta'],
                         'mdcs': r['mdcs'], 'items': [{k: x[k] for k in ('nivel', 'tipo', 'mdc', 'titulo', 'n')} for x in r['items']]})
            ws._save_json(HIST_JSON, hist[-30:])
    return r if completo else publico(r)


# ====================================================================== correcciones (las pide el usuario)
def _volver_al_original(ws, code, refs, etiqueta):
    cambios = []
    for ref in sorted(refs, key=_orden):
        s, a = _partir(ref)
        o = ws.original_content(code, s, a)
        if isinstance(o, dict):
            continue                                       # parte de una fórmula matricial: no se toca desde aquí
        cambios.append({'code': code, 'sheet': s, 'addr': a, 'content': o})
    if not cambios:
        return None
    return ws.edit(cambios[0]['sheet'], cambios, label=etiqueta)


def _formulas_de(c, code, tipo):
    valor, borradas, _ = c.celdas_formulas(code)
    return valor if tipo == 'formula_a_valor' else borradas if tipo == 'formula_borrada' else valor + borradas


def corregir(ws, accion, code, tipo=None):
    """Una corrección pedida desde el control. -> {'mensaje', 'editado': ¿cambió el registro?}"""
    if code not in ws.codes:
        raise ValueError('MdC desconocido.')
    al, c = _al(code), Control(ws)
    if accion == 'reponer':
        refs = _formulas_de(c, code, tipo)
        e = _volver_al_original(ws, code, refs, f'Control de salida: reponer {len(refs)} fórmula(s) de {al}')
        n = len(e['cells']) if e else 0
        return {'editado': bool(e), 'mensaje': f'{al}: {n} fórmula(s) repuesta(s) como en el original. Quedan en el '
                                               f'Registro (se pueden deshacer).' if n else 'No había fórmulas que reponer.'}
    if accion == 'aceptar':
        refs = c.celdas_vinculos(code)[0] if tipo == 'vinculo_nuevo' else _formulas_de(c, code, tipo)
        with ws.lock:
            todo = ws._load_json(ACEPT_JSON, {}) or {}
            mio = todo.setdefault(code, {})
            for ref in refs:
                mio[ref] = _clave(ws.contenido_actual(code, *_partir(ref)))
            ws._save_json(ACEPT_JSON, todo)
        return {'editado': False, 'mensaje': f'{al}: {len(refs)} celda(s) marcadas «a propósito». No se avisan mientras '
                                             f'sigan iguales.'}
    if accion == 'olvidar':
        with ws.lock:
            todo = ws._load_json(ACEPT_JSON, {}) or {}
            n = len(todo.pop(code, {}) or {})
            ws._save_json(ACEPT_JSON, todo)
        return {'editado': False, 'mensaje': f'{al}: se quitó la marca «a propósito» de {n} celda(s).'}
    if accion == 'apuntar':
        return _apuntar(ws, c, code)
    if accion == 'deshacer':
        if tipo not in ('errores', 'total'):
            raise ValueError('Solo se deshacen las ediciones que causaron un error o un total que no cuadra.')
        c.correr([code], con_anexo=False)
        refs = c.causas_de.get((tipo, code)) or set()
        if not refs:
            return {'editado': False, 'mensaje': 'No se encontró la edición que lo causa: no se cambió nada.'}
        e = _volver_al_original(ws, code, refs, f'Control de salida: deshacer {len(refs)} edición(es) de {al} '
                                                f'que causaban {"errores" if tipo == "errores" else "un descuadre"}')
        n = len(e['cells']) if e else 0
        return {'editado': bool(e), 'mensaje': f'{al}: {n} celda(s) vuelven a como venían en el original. Recalcule (o '
                                               f'descargue) para confirmar que el problema se fue.'}
    if accion == 'anexo':
        from .anexo_vivo import AnexoVivo
        r = AnexoVivo(ws).actualizar([code])
        om = '; '.join(f'{_al(x["code"])}: {x["motivo"]}' for x in r.get('omitidos', []))
        if not r.get('celdas'):
            return {'editado': False, 'mensaje': (r.get('mensaje') or 'No se actualizó nada.') + (f' Sin actualizar: {om}.' if om else '')}
        return {'editado': False, 'mensaje': f'Anexo actualizado: {r["celdas"]} celda(s) de {al} (hay copia de '
                                             f'seguridad).' + (f' Sin actualizar: {om}.' if om else '')}
    raise ValueError('Corrección desconocida.')


def _apuntar(ws, c, code):
    """Fórmulas editadas que leen un MdC de otra versión: que lean el MdC de este proyecto (lo mismo que hace «Traer
    fórmulas»). Un vínculo roto, sin archivo reconocible, no se puede adivinar."""
    from . import traer as TR
    refs = c.celdas_vinculos(code)[0]
    fuente = TR.Fuente(ws, None, TR.id_de(ws, code))
    ad = TR.Adaptador(ws, fuente, code)
    cambios, no = [], []
    for ref in refs:
        s, a = _partir(ref)
        f = ws.contenido_actual(code, s, a)
        try:
            nf, _ = ad.adaptar(s, a, s, a, f)
        except TR.NoSePuede as e:
            no.append(f'{ref}: {e}')
            continue
        if nf != f:
            ad.guardar_celdas(nf)
            cambios.append({'code': code, 'sheet': s, 'addr': a, 'content': nf})
    e = None
    if cambios:
        with ws.lock:
            V.registrar(ws, code, {n: u for n, u in ad.usados.items() if u['celdas']})
            e = ws.edit(cambios[0]['sheet'], cambios, label=f'Control de salida: {len(cambios)} vínculo(s) de {_al(code)} '
                                                             f'al MdC del proyecto')
    n = len(e['cells']) if e else 0
    msg = f'{_al(code)}: {n} fórmula(s) leen ahora el MdC del proyecto.' if n else 'No se cambió ninguna fórmula.'
    if no:
        msg += f' {len(no)} no se pudieron: {no[0]}' + (' …' if len(no) > 1 else '')
    return {'editado': bool(e), 'mensaje': msg}


# ====================================================================== reporte en un libro aparte
ESTADO_TXT = {'validado': 'Salida validada', 'con_advertencias': 'Con advertencias por revisar',
              'bloqueado': 'No validada (hay bloqueos)'}
NIVEL_TXT = {'bloqueo': 'Bloqueo', 'advertencia': 'Advertencia', 'info': 'Información'}


def reporte_xlsx(r, ruta, archivos=None):
    """Libro «Control de salida»: Resumen, Hallazgos (uno por fila) y Celdas (todas, una por fila).
    r: resultado de controlar(..., completo=True). archivos: {código o 'anexo': nombre del archivo entregado}."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    colores = {'bloqueo': 'FEE2E2', 'advertencia': 'FEF3C7', 'info': 'F3F4F6'}
    negrita = Font(bold=True)
    cab_fill, cab_font = PatternFill('solid', fgColor='1F2937'), Font(bold=True, color='FFFFFF')
    wb = openpyxl.Workbook()
    res = wb.active
    res.title = 'Resumen'
    res['A1'] = 'Control de salida · MdC Studio'
    res['A1'].font = Font(bold=True, size=14)
    filas = [('Fecha', r['fecha'].replace('T', ' ')), ('Estado', ESTADO_TXT.get(r['estado'], r['estado'])),
             ('MdC revisados', ', '.join(_al(x) for x in r['mdcs'])),
             ('Bloqueos', r['cuenta']['bloqueo']), ('Advertencias', r['cuenta']['advertencia']),
             ('Información', r['cuenta']['info'])]
    if r.get('pendientes'):
        filas.append(('Sin recalcular', ', '.join(_al(x) for x in r['pendientes'])))
    for i, (k, v) in enumerate(filas, 3):
        res.cell(i, 1, k).font = negrita
        res.cell(i, 2, v)
    i = len(filas) + 4
    if archivos:
        res.cell(i, 1, 'Archivos').font = negrita
        for code, nombre in archivos.items():
            res.cell(i, 2, f'Anexo: {nombre}' if code == 'anexo' else f'{_al(code)}: {nombre}')
            i += 1
        i += 1
    for t in ('Criterio: se compara cada archivo con el que entró. Lo que ya venía en la entrada se informa como '
              '«Información» y no es un problema de la salida.',
              'Bloqueo: la entrega no se puede dar por validada. Advertencia: requiere una decisión (puede ser a propósito).',
              'Las correcciones se hacen en MdC Studio (cuadro «Descargar», botones de cada hallazgo) y quedan en el Registro.'):
        res.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
        res.merge_cells(start_row=i, start_column=1, end_row=i, end_column=4)
        res.row_dimensions[i].height = 32
        i += 1
    res.column_dimensions['A'].width = 18
    res.column_dimensions['B'].width = 70

    hal = wb.create_sheet('Hallazgos')
    hal.append(['Nivel', 'MdC', 'Qué pasó', 'Detalle', 'Celdas', 'Ejemplos', 'Lo causó (ediciones)'])
    for x in r['items']:
        causas = x.get('causas') or []
        hal.append([NIVEL_TXT[x['nivel']], x.get('alias') or '', x['titulo'], x.get('detalle') or '', x['n'],
                    ', '.join(x['celdas']) + (' …' if x['n'] > len(x['celdas']) else ''),
                    ', '.join(causas) + (' …' if x.get('n_causas', 0) > len(causas) else '')])
        fill = PatternFill('solid', fgColor=colores[x['nivel']])
        for c in hal[hal.max_row]:
            c.fill = fill
            c.alignment = Alignment(wrap_text=True, vertical='top')
    for j, w in enumerate((13, 10, 60, 60, 8, 50, 40), 1):
        hal.column_dimensions[GL(j)].width = w

    cel = wb.create_sheet('Celdas')
    cel.append(['Nivel', 'MdC', 'Hoja', 'Celda', 'Qué pasó'])
    for x in r['items']:
        for ref in x.get('_todas') or x['celdas']:
            h, a = _partir(ref)
            cel.append([NIVEL_TXT[x['nivel']], x.get('alias') or '', h, a, x['titulo']])
    for j, w in enumerate((13, 10, 24, 10, 70), 1):
        cel.column_dimensions[GL(j)].width = w

    for hoja in (hal, cel):
        for c in hoja[1]:
            c.fill, c.font = cab_fill, cab_font
        hoja.freeze_panes = 'A2'
        hoja.auto_filter.ref = hoja.dimensions
    wb.save(ruta)
    return ruta
