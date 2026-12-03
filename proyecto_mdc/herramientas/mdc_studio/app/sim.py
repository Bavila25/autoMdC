"""Simulador de margen y parámetros para MdC Studio.

Base matemática (verificada contra el MdC Independiente_Mg25 y recálculos en LibreOffice):
el precio de cada línea de servicio (LS) en INCOMES DETAIL es

    precio = coste / ((1 - margen_LS - impuesto_negocio - impuesto_local_LS) * (1 - factor_año_LS))

con DASHBOARD!C19 = "MARGEN". Por eso, cambiar el margen de m0 a m1 multiplica TODOS los precios
de esa LS (fees por perfil, precio hora, jornada, mensual, anual, total) por

    f = (1 - m0 - t) / (1 - m1 - t)

y deja intactos los deflactores (son cocientes entre años de la misma LS). El cálculo es exacto:
no requiere recalcular el libro. Las horas, FTE y costos sí requieren recalcular.
"""
import re

from openpyxl.utils import column_index_from_string as ci

LS_ROWS = list(range(1, 11))
LS_NOMBRES = ['Mesa de Ayuda y Mesa Móvil', 'Adquirencia, ATMs y Soporte Canales', 'FU Producción, Entornos Previos, MET',
              'Continuidad', 'Serv. Esp. Security', 'Licencias & Automatización', 'Automatización flujo de proceso',
              'Act. SO y SW Base', 'Sop. Esp. Infra No Productivo', 'Serv. Ad. Nivel 1']
# Bloques del modelo comercial (para el "Resumen integrado")
BLOQUE_LS = {'M01': [1], 'M02': [2], 'M03': [3, 4, 5, 6, 7, 8, 9, 10]}
ALCANCE_LS = {  # LS que cotiza cada escenario (igual que la hoja Resumen del MdC)
    'IND_1': list(range(1, 11)), 'IND': list(range(1, 11)), 'IND_MG25': list(range(1, 11)),
    'BLQ': list(range(1, 11)), 'T123': list(range(1, 11)),
    'B12': [1, 2], 'B13': [1, 3, 4, 5, 6, 7, 8, 9, 10], 'B23': list(range(2, 11)),
}
MODALIDADES = [  # (id, título, hoja del anexo, código de MdC dueño, filtro de "ID alcance")
    ('T123', 'Integral · 05_Integral', '05_Integral', 'T123', None),
    ('IND', 'Servicios · 02_Servicios', '02_Servicios', 'IND', None),
    ('BLQ', 'Bloques · 03_Bloques', '03_Bloques', 'BLQ', None),
    ('B12', 'B12 · End User + Canales', '04_Combinaciones', 'B12', 'B12'),
    ('B13', 'B13 · End User + Infra', '04_Combinaciones', 'B13', 'B13'),
    ('B23', 'B23 · Canales + Infra', '04_Combinaciones', 'B23', 'B23'),
]
MESA_IDS = {'HELP-UNIT', 'RFP-01', 'RFP-02', 'RFP-03', 'RFP-04', 'RFP-05'}

DEFAULT_PARAMS = [
    {'id': 'horas_tasa', 'label': 'Horas para la tasa (CALCULA_TASA3!AE15)', 'tipo': 'horas_tasa', 'sheet': 'CALCULA_TASA3', 'cells': ['AE15'],
     'nota': 'Re-enlaza a $AE$15 las ~221 celdas de horas escritas como valor fijo y actualiza AP6. Requiere recalcular.'},
    {'id': 'horas_mdc', 'label': 'Horas/año del MdC (COUNTRY DATA!C12)', 'tipo': 'celda', 'sheet': 'COUNTRY DATA', 'cells': ['C12'],
     'nota': 'Horas anuales del recurso local en el MdC. Requiere recalcular.'},
    {'id': 'sec_he', 'label': 'Security año 5 · horas extra (Costos Relacionados!P170)', 'tipo': 'celda', 'sheet': 'Costos Relacionados', 'cells': ['P170'],
     'nota': 'Ver1.0: IND_1 tenía 0 y el resto 60. Requiere recalcular.'},
    {'id': 'sec_mov', 'label': 'Security año 5 · movilidad (Costos Relacionados!P171)', 'tipo': 'celda', 'sheet': 'Costos Relacionados', 'cells': ['P171'],
     'nota': 'Ver1.0: IND_1 tenía 0 y el resto 10. Requiere recalcular.'},
    {'id': 'tc', 'label': 'Tipo de cambio EUR/PEN (DATA INPUT!D8)', 'tipo': 'celda', 'sheet': 'DATA INPUT', 'cells': ['D8'],
     'nota': 'Afecta conversiones EUR. Requiere recalcular.'},
]


def _num(x):
    return float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else None


class Simulador:
    def __init__(self, ws):
        self.ws = ws
        params = ws._load_json('parametros.json', None)
        if params is None:
            params = DEFAULT_PARAMS
            ws._save_json('parametros.json', params)
        self.params = params

    # -------------------------------------------------------------- valores base (sin superponer el registro)
    def base(self, code, sheet, addr):
        """Valor calculado vigente (original o última versión recalculada), ignorando ediciones pendientes."""
        ws = self.ws
        m = ws.by_code(code)
        vals, _ = ws._values_override(code, sheet)
        if vals is not None:
            return vals.get(addr)
        d = ws._sheet(m, sheet) or {}
        e = d.get(addr)
        return e[1] if e else None

    def _pending(self, code):
        """Celdas editadas en el registro que aún no están en la última versión recalculada."""
        v = self.ws.latest_recalc()
        inc = set(v['entries']) if v else set()
        return sum(1 for (c, s, a), (_, eid) in self.ws.overlay.items() if c == code and eid not in inc and self.ws.es_pendiente(c, s, a, eid))

    # -------------------------------------------------------------- mapa perfil -> LS
    def perfil_ls(self, code):
        ws = self.ws
        pr = ws._sheet(ws.by_code(code), 'PRICING') or {}
        out = {}
        for r in range(120, 200):
            b = pr.get(f'B{r}', [None])[0]; d = pr.get(f'D{r}', [None, None])
            name = d[1] if d[1] is not None else d[0]
            mm = re.search(r"LS(\d+)'?!", str(b))
            if mm and isinstance(name, str):
                out.setdefault(name.strip(), int(mm.group(1)))
        return out

    # -------------------------------------------------------------- contexto completo
    def contexto(self):
        ws = self.ws
        mdcs = []
        for m in ws.mdcs:
            code = m['code']
            b = lambda s, a: self.base(code, s, a)
            modo = b('DASHBOARD', 'C19')
            ls = []
            for i in LS_ROWS:
                r = 15 + i
                ls.append({
                    'ls': i, 'margen': _num(b('DASHBOARD', f'C{8 + i}')),
                    'impuesto': (_num(b('CONFIGURATION', 'C79')) or 0) + (_num(b('CONFIGURATION', f'C{85 + i}')) or 0),
                    'hora': _num(b('PRICING', f'D{r}')), 'jornada': _num(b('PRICING', f'E{r}')),
                    'mensual': _num(b('PRICING', f'F{r}')), 'anual': _num(b('PRICING', f'G{r}')),
                    'total': _num(b('PRICING', f'H{r}')), 'mes_fte': _num(b('PRICING', f'K{r}')),
                    'anios': [_num(b('INCOMES DETAIL', f'{c}{12 + i}')) for c in 'DEFGH'],
                    'transicion': _num(b('INCOMES DETAIL', f'C{12 + i}')),
                })
            mapa = self.perfil_ls(code)
            lineas = []
            for r in range(8, 43):
                rid = b('02_Servicios', f'D{r}')
                if not rid:
                    continue
                perfil = b('02_Servicios', f'E{r}')
                lsn = 1 if rid in MESA_IDS else mapa.get(str(perfil).strip())
                lineas.append({'id': rid, 'servicio': b('02_Servicios', f'C{r}'), 'perfil': perfil,
                               'unidad': b('02_Servicios', f'F{r}'), 'ls': lsn,
                               'fees': [_num(b('02_Servicios', f'{c}{r}')) for c in 'HJLNP'],
                               'defl': [_num(b('02_Servicios', f'{c}{r}')) for c in 'IKMO']})
            mdcs.append({'code': code, 'name': m['name'], 'color': m['color'],
                         'modo': modo, 'exacto': modo == 'MARGEN',
                         'tc': _num(b('DATA INPUT', 'D8')) or 3.8,
                         'horas_tasa': _num(b('CALCULA_TASA3', 'AE15')), 'horas_mdc': _num(b('COUNTRY DATA', 'C12')),
                         'precio_total': _num(b('PRICING', 'H27')), 'ls': ls, 'lineas': lineas,
                         'pendientes': self._pending(code)})
        # IDs por modalidad (para filtrar 03/04/05)
        ids_mod = {}
        for mid, _, sheet, owner, filtro in MODALIDADES:
            if owner not in ws.codes or sheet not in ws.meta:
                continue
            d = ws._sheet(ws.by_code(owner), sheet) or {}
            ids = []
            for r in range(8, 90):
                a = d.get(f'A{r}', [None])[0]; rid = d.get(f'D{r}', [None])[0]
                if a and rid and (filtro is None or a == filtro):
                    ids.append(rid)
            ids_mod[mid] = ids
        return {'mdcs': mdcs, 'ls_nombres': LS_NOMBRES, 'alcance': ALCANCE_LS,
                'modalidades': [{'id': m[0], 'titulo': m[1], 'hoja': m[2], 'owner': m[3], 'ids': ids_mod.get(m[0], [])}
                                for m in MODALIDADES if m[3] in ws.codes],
                'parametros': self.parametros()}

    # -------------------------------------------------------------- parámetros editables
    def parametros(self):
        ws = self.ws
        out = []
        for p in self.params:
            vals = {}
            for m in ws.mdcs:
                if p['sheet'] not in ws.meta or m['code'] not in ws.meta[p['sheet']]['present']:
                    continue
                cell = p['cells'][0]
                ov = ws.overlay.get((m['code'], p['sheet'], cell))
                vals[m['code']] = {'base': self.base(m['code'], p['sheet'], cell),
                                   'pendiente': ov[0] if ov else None}
            out.append({**p, 'valores': vals})
        return out

    # -------------------------------------------------------------- aplicar al registro
    def aplicar_margen(self, codes, margen, por_ls=None):
        """Convención del MdC Mg25: DASHBOARD!D6 = margen (input visible) y C9 = =D6.
        C10:C18 = =$C$9 salvo las LS con margen propio."""
        por_ls = {int(k): v for k, v in (por_ls or {}).items() if v is not None}
        # Las LS sin margen propio heredan el global. Si LS1 tiene margen propio, C9 deja de ser el
        # global, así que el resto debe apuntar a $D$6 (si no, heredarían el margen de LS1).
        hereda = '=$C$9' if 1 not in por_ls else '=$D$6'
        changes = []
        for code in codes:
            changes.append({'code': code, 'addr': 'D6', 'content': float(margen)})
            changes.append({'code': code, 'addr': 'C9', 'content': '=D6' if 1 not in por_ls else float(por_ls[1])})
            for i in range(2, 11):
                changes.append({'code': code, 'addr': f'C{8 + i}', 'content': float(por_ls[i]) if i in por_ls else hereda})
        etiqueta = f'Margen {margen:.2%}' + (f' (+{len(por_ls)} LS con margen propio)' if por_ls else '')
        return self.ws.edit('DASHBOARD', changes, label=etiqueta + ' · simulador')

    def aplicar_parametro(self, pid, codes, valor):
        ws = self.ws
        p = next(x for x in self.params if x['id'] == pid)
        if p['tipo'] == 'horas_tasa':
            changes = []
            for code in codes:
                d = ws._sheet(ws.by_code(code), 'CALCULA_TASA3') or {}
                viejo = d.get('AE15', [None])[0]
                changes.append({'code': code, 'addr': 'AE15', 'content': float(valor)})
                if 'AP6' in d and isinstance(d['AP6'][0], (int, float)):
                    changes.append({'code': code, 'addr': 'AP6', 'content': float(valor)})
                for a, (c, _) in d.items():
                    col = re.match(r'[A-Z]+', a).group(); r = int(a[len(col):])
                    if col == 'AE' and r > 15 and isinstance(c, (int, float)) and not isinstance(c, bool) \
                            and isinstance(viejo, (int, float)) and abs(c - viejo) < 1e-9:
                        changes.append({'code': code, 'addr': a, 'content': '=$AE$15'})
            return ws.edit('CALCULA_TASA3', changes, label=f'Horas para la tasa = {valor:g} (re-enlazadas a $AE$15)')
        changes = [{'code': code, 'addr': cell, 'content': float(valor)} for code in codes for cell in p['cells']]
        return ws.edit(p['sheet'], changes, label=f'{p["label"]} = {valor:g}')
