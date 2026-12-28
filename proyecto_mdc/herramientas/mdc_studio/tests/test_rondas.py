"""Comparativa de rondas: entrada por zip, elección de archivos, reglas ✓ / ▲, notas e informe en Excel."""
import copy
import io
import os
import sys
import tempfile
import unittest
import zipfile

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))
from app import comparativa as K, rondas as R  # noqa: E402

CODES = ['IND', 'BLQ', 'B12', 'B13']
ARCHIVO = {'IND': 'MdC_Independiente_Mg26.xlsx', 'BLQ': 'MdC_Bloques_Mg26.xlsx', 'B12': 'MdC_Combinación_EndUser+Canales_Mg26.xlsx',
           'B13': 'MdC_CombinaciónEnduser+Infra_Mg26.xlsx'}


def base():
    """Hojas clave mínimas: {hoja: {celda: (contenido, valor)}}."""
    dm, cr = {}, {}
    for r, (serv, perfil, q) in enumerate([('Mesa', 'Analista', 5), ('Canales', 'Analista', 2), ('Infra', 'Arquitecto', 3)], 3):
        dm.update({f'C{r}': ('Linea', 'Linea'), f'D{r}': (serv, serv), f'E{r}': (perfil, perfil), f'H{r}': (q, q), f'Q{r}': (20, 20)})
        dm[f'V{r}'] = (f'=H{r}', q)
        for c in range(23, 82):
            dm[f'{K.gl(c)}{r}'] = (f'={K.gl(c - 1)}{r}', q)
    for r in range(229, 239):
        cr[f'C{r}'] = ('Linea', 'Linea')
        for c in range(5, 17):
            col = K.gl(c)
            cr[f'{col}{r}'] = (f'=SUM({K.gl(c + 20)}{r - 200}:{K.gl(c + 20)}{r - 195})', 100)
    return {K.DM: dm, K.CR: cr, K.PR: {'B16': ('Linea', 'Linea'), 'H16': (None, 1000), 'H27': (None, 1000)}, K.DB: {'C9': (0.26, 0.26)},
            K.HNP: {'G85': ("=COSTOSRELACIONADOS!D229", 1200)}, K.CF: {}}


def par(A, B, com=None):
    ed = {}
    for h in B:
        e = {a: (*A[h].get(a, (None, None)), *B[h].get(a, (None, None))) for a in A[h].keys() | B[h].keys()}
        e = {a: x for a, x in e.items() if not K._igual(x[0], x[2])}
        if e:
            ed[h] = e
    errores = {h: [(a, A[h].get(a, (0, None))[1], v) for a, (_c, v) in B[h].items() if K.es_error(v)] for h in B}
    return {'ed': ed, 'recalc': {}, 'errores': {h: e for h, e in errores.items() if e}, 'lectores': {}, 'A': A, 'B': B, 'com': com or {},
            'hojas_nuevas': [], 'hojas_quitadas': [], 'vinculos': [{}, {}]}


def analizar(cambios, refs=None, coms=None):
    """cambios: {code: función(B)} que edita la ronda nueva de ese MdC."""
    pares = {}
    for c in CODES:
        A = base()
        B = copy.deepcopy(A)
        if c in cambios:
            cambios[c](B)
        pares[c] = par(A, B, (coms or {}).get(c))
    an = K.Analisis(pares, refs, None, ({c: ARCHIVO[c] for c in CODES}, {c: ARCHIVO[c] for c in CODES}))
    r = an.correr()
    return {c['id']: c for c in r['cambios']}, r, an


def textos(xs):
    return ' | '.join(x['texto'] for x in xs)


class Reglas(unittest.TestCase):
    def test_misma_correccion_y_el_que_falta(self):
        def one_shot(B, filas=range(229, 239)):
            for r in filas:
                for c in range(5, 17):
                    f, v = B[K.CR][f'{K.gl(c)}{r}']
                    B[K.CR][f'{K.gl(c)}{r}'] = (f'{f}+($D${r}/12)', v + 100)
            B[K.HNP].pop('G85')
        ch = {c: one_shot for c in CODES}
        ch['B13'] = lambda B: one_shot(B, [r for r in range(229, 239) if r != 234])
        d, _r, an = analizar(ch)
        z = d[f'{K.CR}|linea']
        self.assertEqual(z['por_mdc'], {'IND': 'ok', 'BLQ': 'ok', 'B12': 'ok', 'B13': 'alerta'})
        self.assertIn('E234:P234', z['alertas'][0]['texto'])
        self.assertIn('+($D$229/12)', textos(z['razones']))
        h = next(x for x in d.values() if x['hoja'] == K.HNP)               # costo que se movió de hoja: ✓
        self.assertEqual(h['estado'], 'ok')
        self.assertIn('No se perdió', textos(h['razones']))
        cel = an.celdas()[f'{K.CR}|linea']['B13']['filas']                  # las que faltan también se pueden ver
        self.assertEqual((cel[0][0], cel[0][6]), ('E234', 1))

    def test_mes_1_pegado_de_otro_mdc(self):
        def pega(B):
            for r, v in ((3, 2), (4, 2), (5, 1)):
                B[K.DM][f'V{r}'] = (v, v)
                for c in range(23, 82):
                    B[K.DM][f'{K.gl(c)}{r}'] = (B[K.DM][f'{K.gl(c)}{r}'][0], v)
        d, r, _ = analizar({'B12': pega})
        z = d[f'{K.DM}|mes1']
        self.assertEqual(z['estado'], 'alerta')
        self.assertIn('ya no coincide con su cantidad', textos(z['alertas']))
        self.assertEqual(d[f'{K.DM}|resumen_fte']['por_mdc']['B12'], 'alerta')
        self.assertEqual(r['titulares']['revisar'][0]['hoja'], K.DM)

    def test_reparto_entre_perfiles_parecidos(self):
        def reparte(B):
            for r, v in ((3, 4), (4, 3)):                                   # mismo perfil «Analista», total igual
                B[K.DM][f'H{r}'] = (v, v)
                for c in range(22, 82):
                    B[K.DM][f'{K.gl(c)}{r}'] = (B[K.DM][f'{K.gl(c)}{r}'][0], v)
        d, _r, _ = analizar({'IND': reparte})
        z = d[f'{K.DM}|resumen_fte']
        self.assertEqual(z['estado'], 'ok')
        self.assertIn('Reparto de 1 FTE entre el mismo perfil', textos(z['razones']))

    def test_formula_perdida_error_y_dato_igual_en_todos(self):
        d, _r, _ = analizar({'BLQ': lambda B: B[K.DM].update({'X4': (2, 2)}),
                             'B12': lambda B: B[K.DM].update({'Z5': ('=1/0', '#DIV/0!')})})
        self.assertIn('Pegado como valores', textos(d[f'{K.DM}|curva']['alertas']))
        self.assertIn('#DIV/0!', textos(d[f'{K.DM}|errores']['alertas']))
        d, _r, _ = analizar({c: lambda B: B[K.DM].update({'Q3': (22, 22)}) for c in CODES})
        self.assertEqual(d[f'{K.DM}|tasa']['estado'], 'ok')                 # cambiar de valor no es alarma
        d, _r, _ = analizar({'B13': lambda B: B[K.DM].update({'Q3': (200, 200)})})
        self.assertIn('se aleja', textos(d[f'{K.DM}|tasa']['alertas']))

    def test_comentario_del_equipo(self):
        d, _r, _ = analizar({c: lambda B: B[K.DM].update({'Q3': (22, 22)}) for c in CODES},
                            coms={'IND': {K.DM: {'Q3': 'Tasa nueva acordada con Operaciones'}}})
        self.assertIn('equipo', [x['origen'] for x in d[f'{K.DM}|tasa']['razones']])

    def test_rangos(self):
        self.assertEqual(K.rangos(['F235', 'G235', 'H235', 'E236']), 'F235:H235, E236')
        self.assertEqual(K.rangos(['A1', 'A3', 'A5'], 2), 'A1, A3 y 1 tramo más')
        self.assertEqual((K.n_txt(1234.5), K.n_txt(2.5), K.n_txt(10)), ('1.234', '2,5', '10'))


def completo(B):
    """Agrega a las hojas mínimas dos ítems de costo y dos servicios cotizables."""
    for r, (n, pu, q) in enumerate([('Laptop: HP\nRAM 16 GB', 41, 6), ('Licencia', 10, 6)], 7):
        B[K.CR].update({f'C{r}': ('Mesa', 'Mesa'), f'D{r}': (n, n), f'E{r}': (pu, pu), f'H{r}': ('Mensual', 'Mensual')})
        B[K.CR].update({f'{c}{r}': ('=DIMENSIONAMIENTO!V3', q) for c in 'LMNOP'})
    for c, (h, r0, _r1) in K.BLOQUE.items():
        for i, (rfp, n) in enumerate([('RFP-01', 'Analista N1'), ('RFP-02', 'Arquitecto')]):
            B.setdefault(h, {}).update({f'C{r0 + i}': ('Mesa', 'Mesa'), f'D{r0 + i}': (rfp, rfp), f'E{r0 + i}': (n, n),
                                        f'F{r0 + i}': ('FTE / mes', 'FTE / mes'), f'G{r0 + i}': (1, 1), f'H{r0 + i}': (None, 100)})
    return B


def editar(cambios):
    pares = {}
    for c in CODES:
        A = completo(base())
        B = copy.deepcopy(A)
        if c in cambios:
            cambios[c](B)
        pares[c] = par(A, B)
    r = K.Analisis(pares, None, None, ({c: ARCHIVO[c] for c in CODES}, {c: ARCHIVO[c] for c in CODES})).correr()
    return r['ediciones'], {c['id']: c for c in r['cambios']}


def pon(hoja, **cs):
    return lambda B: B[hoja].update({a: (v, v) for a, v in cs.items()})


class Ediciones(unittest.TestCase):
    """«Qué se editó»: servicios, perfiles e ítems por su nombre."""
    def test_sin_cambios(self):
        e, _ = editar({})
        self.assertEqual((e['n'], e['total']), (0, {'servicio': 2, 'perfil': 3, 'item': 2}))
        self.assertIn('ningún perfil', e['frases']['perfil'])

    def test_perfil_cambiado_por_otro(self):
        e, d = editar({c: pon(K.DM, E5='Ingeniero Cloud', Q5=30) for c in CODES})              # en todos y con su tarifa: ✓
        p = e['perfil'][0]
        self.assertEqual((p['accion'], p['estado'], p['nombre'], len(e['perfil'])), ('cambiado', 'ok', 'Arquitecto', 1))
        self.assertIn({'campo': 'Perfil', 'a': 'Arquitecto', 'b': 'Ingeniero Cloud', 'mdc': CODES}, p['cambios'])
        self.assertNotIn('Son textos', textos(d[f'{K.DM}|txt']['razones']))
        e, d = editar({c: pon(K.DM, E5='Ingeniero Cloud') for c in CODES})                     # sin tocar salario ni tarifa: ▲
        self.assertIn('pero no su salario ni su tarifa', textos(e['perfil'][0]['alertas']))
        self.assertEqual(d[f'{K.DM}|txt']['estado'], 'alerta')                                 # y también en la tabla
        e, _ = editar({c: pon(K.DM, E5='Ingeniero Cloud', Q5=30) for c in CODES if c != 'B13'})
        self.assertEqual(e['perfil'][0]['por_mdc'], {'IND': 'ok', 'BLQ': 'ok', 'B12': 'ok', 'B13': 'alerta'})
        e, _ = editar({c: pon(K.DM, E5='  arquitécto ') for c in CODES})                       # solo la escritura
        self.assertEqual((e['perfil'][0]['accion'], e['perfil'][0]['estado']), ('editado', 'ok'))

    def test_nivel_y_tarifa(self):
        e, _ = editar({'IND': pon(K.DM, G4='Senior')})
        self.assertEqual((e['perfil'][0]['accion'], e['perfil'][0]['estado']), ('cambiado', 'alerta'))
        self.assertIn('El nivel cambió solo en Independiente', textos(e['perfil'][0]['alertas']))
        e, _ = editar({'B12': pon(K.DM, Q4=0)})
        self.assertIn('La tarifa actual quedó en 0 solo en End User + Canales', textos(e['perfil'][0]['alertas']))

    def test_perfil_insertado_no_mueve_a_los_demas(self):
        def inserta(B):
            fila = lambda r: {a: v for a, v in B[K.DM].items() if K.pos(a)[0] == r}     # noqa: E731
            f4, f5 = fila(4), fila(5)
            B[K.DM].update({f'{K.gl(K.pos(a)[1])}6': v for a, v in f5.items()})
            B[K.DM].update({f'{K.gl(K.pos(a)[1])}5': v for a, v in f4.items()})
            B[K.DM].update({f'{K.gl(K.pos(a)[1])}4': v for a, v in f5.items()})
            B[K.DM]['E4'] = ('Agente nuevo', 'Agente nuevo')
        e, _ = editar({c: inserta for c in CODES})
        self.assertEqual([(p['accion'], p['nombre'], p['estado']) for p in e['perfil']], [('agregado', 'Agente nuevo', 'ok')])
        e, _ = editar({'BLQ': inserta})
        self.assertIn('falta en Independiente', textos(e['perfil'][0]['alertas']))

    def test_perfil_quitado(self):
        def quita(B):
            for a in [a for a in B[K.DM] if K.pos(a)[0] == 4]:
                del B[K.DM][a]
        e, _ = editar({'IND': quita, 'BLQ': quita})
        p = e['perfil'][0]
        self.assertEqual((p['accion'], p['mdc'], p['estado']), ('quitado', ['IND', 'BLQ'], 'alerta'))
        self.assertIn('sigue en End User + Canales', textos(p['alertas']))

    def test_servicio_renombrado(self):
        def otro(c):
            h, r0, _ = K.BLOQUE[c]
            return pon(h, **{f'E{r0}': 'Analista N2'})
        e, _ = editar({c: otro(c) for c in CODES})
        self.assertEqual([(s['accion'], s['estado'], s['cambios'][0]['b']) for s in e['servicio']], [('cambiado', 'ok', 'Analista N2')])
        e, _ = editar({c: otro(c) for c in CODES if c != 'BLQ'})
        self.assertEqual(e['servicio'][0]['por_mdc']['BLQ'], 'alerta')
        e, _ = editar({c: pon(K.PR, B16='Mesa Digital') for c in CODES if c != 'B12'})         # línea de servicio
        self.assertEqual((e['servicio'][0]['accion'], e['servicio'][0]['donde'], e['servicio'][0]['por_mdc']['B12']), ('cambiado', 'Línea de servicio', 'alerta'))

    def test_item_precio_ficha_y_cantidad(self):
        e, _ = editar({c: pon(K.CR, D7='Laptop: HP\nRAM 32 GB', E7=55) for c in CODES})
        i = e['item'][0]
        self.assertEqual(i['estado'], 'ok')
        self.assertEqual([(x['campo'], x['a'], x['b']) for x in i['cambios']], [('Ítem', '…16 GB', '…32 GB'), ('Precio USD', '41', '55')])
        def formula(B):
            B[K.CR].update({f'{c}8': ('=L7*2', 12) for c in 'LMNOP'})
        e, _ = editar({'IND': formula, 'BLQ': formula})                                        # la mitad con otra fórmula
        i = e['item'][0]
        self.assertEqual(i['por_mdc'], {'IND': 'ok', 'BLQ': 'ok', 'B12': 'alerta', 'B13': 'alerta'})
        self.assertIn('Aquí sigue «=DIMENSIONAMIENTO!V3»', textos(i['alertas']))
        self.assertEqual(i['anios']['IND'], [[6] * 5, [12] * 5])

    def test_nota_de_grupo(self):
        g = {'id': 'edg|perfil|x', 'estado': 'alerta', 'texto': 'motivo', 'mdc': ['IND'], 'n': 3, 'nombres': []}
        fila = lambda i, *m: {'id': i, 'estado': 'alerta', 'alertas': [{'texto': x, 'grupo': x, 'mdc': ['IND']} for x in m]}  # noqa: E731
        e = {'grupos': {'perfil': [g]}, 'perfil': [fila('a', 'motivo'), fila('b', 'motivo', 'otro')]}
        R.Rondas._aclarar(e, {'edg|perfil|x': {'texto': 'acordado', 'aclara': True}})
        self.assertEqual([p['estado'] for p in e['perfil']], ['ok', 'alerta'])                 # «b» tiene otro motivo
        self.assertEqual(e['n_alerta'], 1)


def libro(valores=None):
    wb = openpyxl.Workbook()
    wb.active.title = 'PRICING'
    for h in ('Dimensionamiento', 'Costos Relacionados'):
        wb.create_sheet(h)
    H = base()
    for h in ('Dimensionamiento', 'Costos Relacionados'):
        for a, (c, _v) in H[h].items():
            wb[h][a] = c
    for (h, a), v in (valores or {}).items():
        wb[h][a] = v
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def hacer_zip(entradas):
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w') as z:
        for n, d in entradas:
            z.writestr(n, d)
    b.seek(0)
    return b


class Guardado(unittest.TestCase):
    def setUp(self):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.raiz = t.name
        self.R = R.Rondas(t.name)
        os.environ['MDC_WORKERS'] = '1'
        self.addCleanup(os.environ.pop, 'MDC_WORKERS', None)

    def test_zip_elige_archivos_y_no_sale_de_su_carpeta(self):
        x = libro()
        r = self.R.desde_zip(hacer_zip([('R/OLD/MdC_Independiente_Mg25.xlsx', x), ('R/MdC_Independiente_Mg26.xlsx', x),
                                        ('../../fuera_Bloques_Mg26.xlsx', x), ('R/Copia de MdC_Bloques_Mg20.xlsx', x),
                                        ('R/~$temporal.xlsx', b'x'), ('R/nota.txt', b'x')]), '3', '', 'R.zip')
        uso = {f['nombre']: f['uso'] for f in r['archivos']}
        self.assertEqual(uso, {'MdC_Independiente_Mg25.xlsx': 'no', 'MdC_Independiente_Mg26.xlsx': 'si',
                               'fuera_Bloques_Mg26.xlsx': 'si', 'Copia de MdC_Bloques_Mg20.xlsx': 'ref'})
        dentro = {f for _d, _s, fs in os.walk(self.raiz) for f in fs}
        self.assertEqual(dentro, {'ronda.json', 'f00.xlsx', 'f01.xlsx', 'f02.xlsx', 'f03.xlsx'})
        self.assertFalse(os.path.exists(os.path.join(self.raiz, '..', 'fuera_Bloques_Mg26.xlsx')))
        otra = next(f for f in r['archivos'] if f['uso'] == 'ref')
        r = self.R.editar(r['id'], {'archivos': [{'archivo': otra['archivo'], 'uso': 'si'}]})
        self.assertEqual(sorted(f['uso'] for f in r['archivos'] if f['code'] == 'BLQ'), ['ref', 'si'])   # uno solo por MdC

    def test_zip_sin_mdc(self):
        for z in (io.BytesIO(b'no es zip'), hacer_zip([('a.txt', b'x')]), hacer_zip([('a.xlsx', b'x')])):
            with self.assertRaises(ValueError):
                self.R.desde_zip(z)
        self.assertEqual(self.R.listar(), [])
        with self.assertRaises(ValueError):
            self.R.leer('../otro')

    def test_comparar_nota_y_excel(self):
        nuevo = libro({('Dimensionamiento', 'Q3'): 200})
        a = self.R.desde_zip(hacer_zip([(ARCHIVO['IND'], libro()), (ARCHIVO['BLQ'], libro())]), '2')
        b = self.R.desde_zip(hacer_zip([(ARCHIVO['IND'], libro()), (ARCHIVO['BLQ'], nuevo)]), '3')
        self.R.comparar(a['id'], b['id'], esperar=True)
        self.assertIsNone(self.R.tarea['error'])
        r = self.R.informe(a['id'], b['id'])
        self.assertEqual((r['rondas'], r['n_alerta'], r['desactualizado']), (['Ronda 2', 'Ronda 3'], 1, False))
        cid = f'{K.DM}|tasa'
        self.assertEqual(self.R.celdas(a['id'], b['id'], cid, 'BLQ')['filas'][0][0], 'Q3')
        self.R.anotar(a['id'], b['id'], cid, '=Tasa acordada', True, 'Ana')
        r = self.R.informe(a['id'], b['id'])
        self.assertEqual((r['n_alerta'], r['titulares']['revisar']), (0, []))
        p, nombre = self.R.excel(a['id'], b['id'])
        self.assertEqual(nombre, 'Comparativa Ronda 2 vs Ronda 3.xlsx')
        wb = openpyxl.load_workbook(p)
        self.assertEqual(wb.sheetnames[:3], ['Resumen', 'Qué se editó', 'Cambios'])
        self.assertEqual([c.value for c in wb['Qué se editó'][2]][1:9], ['Perfiles', 'Editado', 'Analista', 'Mesa', 3, 'Tarifa actual', '20', '200'])
        eid = r['ediciones']['perfil'][0]['id']
        self.R.anotar(a['id'], b['id'], eid, 'Acordado con Operaciones', True)
        self.assertEqual(self.R.informe(a['id'], b['id'])['ediciones']['n_alerta'], 0)
        with self.assertRaises(ValueError):
            self.R.anotar(a['id'], b['id'], 'ed|no|existe', 'x', True)
        self.assertFalse([c.coordinate for w in wb for f in w for c in f if c.data_type == 'f'])          # textos, nunca fórmulas
        self.assertIn('Aclarado: =Tasa acordada', [c.value for f in wb['Cambios'] for c in f])
        self.R.eliminar(a['id'])
        self.assertEqual((len(self.R.listar()), os.listdir(self.R.informes)), (1, []))


if __name__ == '__main__':
    unittest.main()
