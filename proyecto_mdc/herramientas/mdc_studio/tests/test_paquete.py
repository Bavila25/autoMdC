"""Cambios automáticos (app/paquete.py): margen por precio objetivo, propagación desde el Indep, vista previa,
ejecución de punta a punta con el Anexo, deshacer y reporte. Con libros sintéticos (sin datos del cliente).

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_paquete.py
"""
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import paquete as P  # noqa: E402
from app.model import Workspace, md5  # noqa: E402

FILAS = range(8, 43)
TAX, TAXLS, M0 = 0.05, 0.01, 0.23
T = TAX + TAXLS
TOTALES = [1_000_000.0, 500_000.0, 300_000.0, 200_000.0, 100_000.0, 80_000.0, 60_000.0, 40_000.0, 20_000.0, 10_000.0]
IND = 'MdC_Independiente_Mg25.xlsx'
BLQ = 'MdC_Bloques_Mg25.xlsx'
ANEXO = 'Anexo_7_Plantilla_Mg25.xlsx'


def ls_de(r):
    return 1 if r < 20 else 2


def servicios(sh):
    """Bloque de precios con valores (como el Anexo): Fee A1 y la cadena de deflactores."""
    sh['H7'] = 'Fee unitario A1'
    for r in FILAS:
        sh[f'A{r}'] = 'Servicios'
        sh[f'D{r}'] = f'RFP-{r:02d}'
        sh[f'E{r}'] = f'Perfil {r}'
        h, i, k, m, o = 1000.0 + r, 0.1, 0.05, 0.02, 0.0
        j = h * (1 - i); l_ = j * (1 - k); n = l_ * (1 - m); p = n * (1 - o)
        for col, v in zip('HIJKLMNOP', (h, i, j, k, l_, m, n, o, p)):
            sh[f'{col}{r}'] = v


def crear_mdc(ruta, hoja='02_Servicios', propio=None):
    """MdC con valores (sin fórmulas que recalcular): margen 23 % en DASHBOARD!C9:C18 y precios por LS."""
    wb = openpyxl.Workbook()
    d = wb.active
    d.title = 'DASHBOARD'
    d['D6'], d['C19'] = M0, 'MARGEN'
    for i in range(1, 11):
        d[f'C{8 + i}'] = M0
    c = wb.create_sheet('CONFIGURATION')
    c['C79'] = TAX
    for i in range(1, 11):
        c[f'C{85 + i}'] = TAXLS
    p = wb.create_sheet('PRICING')
    for i, tot in enumerate(TOTALES, 1):
        p[f'H{15 + i}'] = tot
    p['H27'] = sum(TOTALES)
    for k, r in enumerate(FILAS):
        p[f'B{120 + k}'] = f"='LS{ls_de(r)}'!F{r}"
        p[f'D{120 + k}'] = f'Perfil {r}'
    dim = wb.create_sheet('Dimensionamiento')
    dim['A2'], dim['F2'], dim['I2'], dim['S2'] = 'Perfil', 'FTE', 'Sueldo', 'Mes 1'   # rótulos, como en el MdC real
    for r in range(3, 30):
        dim[f'A{r}'] = f'Perfil {r}'
        dim[f'F{r}'], dim[f'I{r}'], dim[f'S{r}'] = 2, 1000.0, 2
    for k, v in (propio or {}).items():
        dim[k] = v
    pa = wb.create_sheet('PARAMETERS')
    pa['K229'] = 'IPC'
    for i, col in enumerate('LMNOPQ'):
        pa[f'{col}228'] = f'Año {i + 1}'
        pa[f'{col}229'] = 0.02
    servicios(wb.create_sheet(hoja))
    wb.save(ruta)


def crear_anexo(ruta):
    wb = openpyxl.Workbook()
    wb.active.title = '01_Cobertura'
    servicios(wb.create_sheet('02_Servicios'))
    servicios(wb.create_sheet('03_Bloques'))
    wb.create_sheet('04_Combinaciones')                 # como el Anexo real (aquí sin MdC que las llenen)
    wb.create_sheet('05_Integral')
    dot = wb.create_sheet('08_Dotacion')
    for r in FILAS:
        dot[f'A{r}'] = f'RFP-{r:02d}'
    wb.save(ruta)


def esperar(paq, maximo=900):
    t0 = time.time()
    while paq.job['running'] and time.time() - t0 < maximo:
        time.sleep(.2)
    return paq.job


class Base(unittest.TestCase):
    archivos = (IND,)

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        root = Path(self.temp.name)
        (root / 'originales').mkdir()
        for f in self.archivos:
            if f == BLQ:
                crear_mdc(root / 'originales' / f, '03_Bloques', propio={'I4': 1200.0})
            else:
                crear_mdc(root / 'originales' / f)
        crear_anexo(root / 'originales' / ANEXO)
        self.w = Workspace(str(root))
        with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
            self.w._index()
        self.paq = P.Paquetes()
        self.anexo = os.path.join(self.w.orig_dir, ANEXO)


class MatematicaTests(unittest.TestCase):
    ls = [{'margen': M0, 'impuesto': T, 'total': t} for t in TOTALES]

    def test_margen_unico_igual_a_la_formula_cerrada(self):
        p0 = sum(TOTALES)
        nuevos, precio = P.resolver_margen(self.ls, list(range(1, 11)), p0 * 0.95)
        m1 = 1 - T - (1 - M0 - T) / 0.95                       # todas las LS con el mismo impuesto
        self.assertTrue(all(abs(m - m1) < 1e-12 for m in nuevos))
        self.assertAlmostEqual(precio, p0 * 0.95, delta=1e-6)

    def test_mantener_precio_deja_el_margen(self):
        nuevos, _ = P.resolver_margen(self.ls, list(range(1, 11)), sum(TOTALES))
        self.assertTrue(all(abs(m - M0) < 1e-12 for m in nuevos))

    def test_alcance_y_margenes_propios_conservan_la_diferencia(self):
        ls = [dict(x) for x in self.ls]
        ls[0]['margen'] = 0.18                                  # LS1 con margen propio
        alcance = [1, 2]                                        # como EU+Can
        obj = 1.02 * (TOTALES[0] + TOTALES[1])
        nuevos, precio = P.resolver_margen(ls, alcance, obj)
        self.assertAlmostEqual(precio, obj, delta=1e-6)
        self.assertAlmostEqual(nuevos[1] - nuevos[0], M0 - 0.18, places=12)
        self.assertAlmostEqual(P.precio_con_margenes(ls, alcance, nuevos), obj, delta=1e-6)

    def test_objetivo_inalcanzable(self):
        with self.assertRaises(ValueError):
            P.resolver_margen(self.ls, list(range(1, 11)), sum(TOTALES) * 10)
        with self.assertRaises(ValueError):
            P.resolver_margen(self.ls, list(range(1, 11)), -5)

    def test_celdas_con_la_convencion_mg25(self):
        ch = {c['addr']: c['content'] for c in P.cambios_margen('IND', [0.25] * 10)}
        self.assertEqual((ch['D6'], ch['C9'], ch['C10'], ch['C18']), (0.25, '=D6', '=$C$9', '=$C$9'))
        ch = {c['addr']: c['content'] for c in P.cambios_margen('IND', [0.2] + [0.25] * 9)}
        self.assertEqual((ch['D6'], ch['C9'], ch['C10']), (0.25, 0.2, '=$D$6'))   # LS1 propio: el resto lee D6
        ch = {c['addr']: c['content'] for c in P.cambios_margen('IND', [0.25] * 9 + [0.3])}
        self.assertEqual((ch['C9'], ch['C17'], ch['C18']), ('=D6', '=$C$9', 0.3))


class PropagacionTests(Base):
    archivos = (IND, BLQ)

    def test_propaga_solo_donde_estaba_igual(self):
        self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I3', 'content': 1100.0},
                                         {'code': 'IND', 'addr': 'I4', 'content': 1300.0}], label='Indep')
        self.w.edit('02_Servicios', [{'code': 'IND', 'addr': 'H8', 'content': 5.0}], label='precio fijo')
        self.w.edit('PARAMETERS', [{'code': 'IND', 'addr': 'L229', 'content': 0.03},
                                   {'code': 'BLQ', 'addr': 'L229', 'content': 0.03}], label='IPC')
        pr = P.propagacion(self.w, 'IND', ['BLQ'])
        self.assertEqual([(c['sheet'], c['addr'], c['content']) for c in pr['cambios']['BLQ']],
                         [('Dimensionamiento', 'I3', 1100.0)])
        self.assertEqual(pr['conteo']['BLQ'], {'propaga': 1, 'igual': 1, 'conflicto': 1, 'corrida': 0, 'sin_calce': 0, 'sin_hoja': 0})
        self.assertEqual(pr['conflictos'][0][:4], ['BLQ', 'Dimensionamiento', 'I4', 1300.0])   # valor propio: no se toca
        self.assertEqual(pr['celdas_origen'], 3)                                               # 02_Servicios no cuenta


class PrevisualizarTests(Base):
    def receta(self, **kw):
        return {'nombre': 'Prueba', 'palancas': [{'id': 'sueldos', 'pct': 10, 'ls': [1]}],
                'margen': {'modo': 'objetivo', 'tipo': 'variacion', 'variacion': 0}, **kw}

    def test_pasos_y_estimacion(self):
        with patch.object(Workspace, 'recalculador', return_value='Excel'):
            pr = self.paq.previsualizar(self.w, self.receta())
        self.assertEqual([p['id'] for p in pr['pasos']], ['palancas', 'recalculo', 'margen_objetivo', 'anexo', 'confirmar'])
        self.assertEqual(pr['bloqueos'], [])
        self.assertEqual(pr['palancas'][0]['por_mdc'], {'IND': 22})                  # filas 3-24 = LS1
        self.assertTrue(pr['margen'][0]['estimado'])                                 # sus costos cambian
        self.assertAlmostEqual(pr['margen'][0]['precio_despues'], sum(TOTALES), delta=1e-6)
        self.assertEqual(pr['recalcular'], ['IND'])

    def test_sin_motor_de_recalculo_bloquea_las_palancas(self):
        with patch.object(Workspace, 'recalculador', return_value=None):
            pr = self.paq.previsualizar(self.w, self.receta())
        self.assertTrue(any('Excel o LibreOffice' in b for b in pr['bloqueos']))
        with patch.object(Workspace, 'recalculador', return_value=None):            # solo margen: no hace falta
            pr = self.paq.previsualizar(self.w, {'margen': {'modo': 'fijar', 'valor': 0.25}, 'confirmar': False})
        self.assertEqual(pr['bloqueos'], [])
        self.assertEqual([p['id'] for p in pr['pasos']], ['margen_fijo', 'anexo'])

    def test_receta_vacia_y_valores_invalidos(self):
        self.assertTrue(self.paq.previsualizar(self.w, {})['bloqueos'])
        with self.assertRaises(ValueError):
            self.paq.normalizar(self.w, {'margen': {'modo': 'fijar'}})
        with self.assertRaises(ValueError):
            self.paq.normalizar(self.w, {'margen': {'modo': 'fijar', 'valor': 0.95}})
        with self.assertRaises(ValueError):
            self.paq.normalizar(self.w, {'margen': {'modo': 'objetivo', 'tipo': 'precio', 'precios': {}}})


class EjecutarTests(Base):
    def test_precio_objetivo_exacto_anexo_y_deshacer(self):
        md5_0 = md5(self.anexo)
        receta = {'nombre': 'Bajar 5 %', 'margen': {'modo': 'objetivo', 'tipo': 'variacion', 'variacion': -0.05},
                  'confirmar': False}
        self.paq.ejecutar(self.w, receta)
        j = esperar(self.paq)
        self.assertIsNone(j['error'], j['error'])
        rec = j['resultado']
        estados = {p['id']: p['estado'] for p in rec['pasos']}
        self.assertEqual(estados, {'margen_objetivo': 'listo', 'anexo': 'listo'})
        m1 = 1 - T - (1 - M0 - T) / 0.95
        self.assertAlmostEqual(self.w.contenido_actual('IND', 'DASHBOARD', 'D6'), m1, places=12)
        self.assertEqual(self.w.contenido_actual('IND', 'DASHBOARD', 'C10'), '=$C$9')
        self.assertAlmostEqual(P.precio_vigente(self.w, 'IND'), 0.95 * sum(TOTALES), delta=1e-4)
        x = rec['mdcs'][0]
        self.assertAlmostEqual(x['var'], -0.05, places=10)
        self.assertAlmostEqual(x['dif_objetivo'], 0, delta=1e-4)
        # el Anexo tomó el precio exacto: cada fee × 0,95 (el factor de margen), deflactores intactos
        wb = openpyxl.load_workbook(self.anexo, data_only=True)['02_Servicios']
        self.assertAlmostEqual(wb['H8'].value, 1008.0 * 0.95, places=8)
        self.assertAlmostEqual(wb['J8'].value, 1008.0 * 0.9 * 0.95, places=8)
        self.assertEqual(wb['I8'].value, 0.1)
        b = next(b for b in rec['bloques'] if b['code'] == 'IND')
        self.assertEqual(b['lineas'], 35)
        self.assertAlmostEqual(b['var_total'], -0.05, places=10)
        self.assertEqual((b['negativos'], b['fuera_rango']), ([], []))
        self.assertEqual(rec['descargar'], ['mdc:IND', 'anexo'])
        self.assertEqual(self.paq.historial(self.w)[0]['nombre'], 'Bajar 5 %')
        # reporte en Excel
        dst = os.path.join(self.temp.name, 'rep.xlsx')
        self.paq.reporte_xlsx(self.w, rec['id'], dst)
        self.assertEqual(openpyxl.load_workbook(dst).sheetnames,
                         ['Resumen', 'Precios por MdC', 'Anexo por bloque', 'Celdas cambiadas'])
        # deshacer: el registro y el Anexo vuelven a como estaban
        r = self.paq.deshacer(self.w, rec['id'])
        self.assertEqual(r['revertidas'], 1)
        self.assertEqual(self.w.journal, [])
        self.assertEqual(md5(self.anexo), md5_0)
        self.assertIn('volvió', r['anexo'])
        with self.assertRaises(ValueError):
            self.paq.deshacer(self.w, rec['id'])

    def test_deshacer_no_pisa_un_anexo_tocado_despues(self):
        self.paq.ejecutar(self.w, {'margen': {'modo': 'fijar', 'valor': 0.25}, 'confirmar': False})
        rec = esperar(self.paq)['resultado']
        wb = openpyxl.load_workbook(self.anexo)
        wb['01_Cobertura']['A1'] = 'tocado a mano'
        wb.save(self.anexo)
        r = self.paq.deshacer(self.w, rec['id'])
        self.assertIn('se modificó después', r['anexo'])
        self.assertEqual(openpyxl.load_workbook(self.anexo)['01_Cobertura']['A1'].value, 'tocado a mano')

    def test_palancas_recalculo_y_cancelar(self):
        llamadas = []

        def falso_recalculo(paq_self, ws, nota):
            llamadas.append(sorted(ws.codigos_pendientes()))
            return []
        with patch.object(P.Paquetes, '_recalcular', falso_recalculo), \
                patch.object(Workspace, 'recalculador', return_value='Excel'):
            self.paq.ejecutar(self.w, {'nombre': 'Sueldos', 'palancas': [{'id': 'sueldos', 'pct': 5}],
                                       'margen': {'modo': 'fijar', 'valor': 0.24}})
            rec = esperar(self.paq)['resultado']
        self.assertIsNone(rec['error'])
        self.assertEqual(llamadas, [['IND'], ['IND']])                               # recálculo y confirmación
        self.assertEqual(len(rec['entradas']), 2)                                    # palanca + margen
        labels = [e['label'] for e in self.w.journal]
        self.assertTrue(all(lb.startswith('Paquete «Sueldos»') for lb in labels))
        self.assertAlmostEqual(self.w.contenido_actual('IND', 'Dimensionamiento', 'I3'), 1050.0)
        self.assertEqual(self.w.contenido_actual('IND', 'DASHBOARD', 'D6'), 0.24)
        # cancelar en mitad: lo hecho queda en el registro y se puede deshacer
        self.paq.job['cancelar'] = True
        with self.assertRaises(InterruptedError):
            self.paq._corte()

    def test_no_corre_dos_a_la_vez(self):
        self.paq.job['running'] = True
        with self.assertRaises(ValueError):                                          # la vista previa lo bloquea
            self.paq.ejecutar(self.w, {'margen': {'modo': 'fijar', 'valor': 0.25}})
        self.paq.job['running'] = False

    def test_recetas_guardadas(self):
        r = self.paq.guardar_receta(self.w, {'nombre': 'Cierre', 'margen': {'modo': 'fijar', 'valor': 0.25}})
        self.assertEqual([x['nombre'] for x in self.paq.recetas(self.w)], ['Cierre'])
        self.paq.guardar_receta(self.w, {'nombre': 'Cierre v2', 'margen': {'modo': 'fijar', 'valor': 0.26}}, r['id'])
        self.assertEqual([x['nombre'] for x in self.paq.recetas(self.w)], ['Cierre v2'])
        self.paq.borrar_receta(self.w, r['id'])
        self.assertEqual(self.paq.recetas(self.w), [])


class SalidaTests(Base):
    """La salida es el juego completo (cada MdC y el Anexo) y se controla contra la entrada: lo que ya venía mal
    en el archivo de entrada no es un problema de la salida."""
    archivos = (IND, BLQ)

    def test_descarga_todos_los_mdc_aunque_no_se_tocaran(self):
        self.paq.ejecutar(self.w, {'margen': {'modo': 'fijar', 'valor': 0.25, 'codes': ['IND']}, 'confirmar': False})
        rec = esperar(self.paq)['resultado']
        self.assertIsNone(rec['error'], rec['error'])
        self.assertEqual(rec['tocados'], ['IND'])
        self.assertEqual(rec['descargar'], ['mdc:IND', 'mdc:BLQ', 'anexo'])
        self.assertIn('anexo_errores', rec)
        self.assertEqual(rec['anexo_errores']['nuevos'], 0)

    def test_deflactores_que_ya_venian_no_son_alerta(self):
        fila = lambda d, i: {'D': d, 'H': 100.0, 'I': i, 'J': 100.0 * (1 - i), 'K': 0.0, 'L': 0, 'M': 0.0, 'N': 0, 'O': 0.0, 'P': 0}
        antes = {'IND': {8: fila('RFP-08', -0.1), 9: fila('RFP-09', 0.1)}}
        despues = {'IND': {8: fila('RFP-08', -0.1), 9: fila('RFP-09', 1.2)}}
        b = next(x for x in P.comparar_bloques(antes, despues, ['IND']) if x['code'] == 'IND')
        self.assertEqual(b['negativos'], ['RFP-08'])                    # sigue informándose el total
        self.assertEqual(b['negativos_nuevos'], [])                      # pero ya venía así: no es alerta
        self.assertEqual(sorted(b['fuera_rango']), ['RFP-08', 'RFP-09'])
        self.assertEqual(b['fuera_nuevos'], ['RFP-09'])                  # este lo dejó el paquete

    def test_errores_nuevos_contra_la_entrada(self):
        self.assertIsNone(P.errores_mdc(self.w, 'IND'))                 # sin cambios: nada que revisar
        self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I3', 'content': 1100.0}], label='usuario')
        v = self.w.save_version('r')
        dst = os.path.join(v['dir'], 'recalc_' + IND)
        wb = openpyxl.load_workbook(self.w.by_code('IND')['path'])
        wb['PRICING']['Z1'] = '#REF!'                                    # error que no venía en la entrada
        wb.save(dst)
        t = time.time() + 5
        os.utime(dst, (t, t))
        v['recalc'] = {'IND': dst}
        e = P.errores_mdc(self.w, 'IND')
        self.assertEqual((e['nuevos'], e['hojas']), (1, {'PRICING': 1}))


class RecalculoDeshechoTests(Base):
    """Tras deshacer algo ya recalculado (p. ej. un paquete confirmado), los valores no pueden salir de ese
    recálculo: el «antes» del siguiente paquete partiría del precio ya cambiado."""

    def _recalculo_falso(self, nota, precio):
        v = self.w.save_version(nota)
        dst = os.path.join(v['dir'], 'recalc_' + IND)
        wb = openpyxl.load_workbook(self.w.by_code('IND')['path'])
        wb['PRICING']['H16'] = precio
        wb.save(dst)
        t = time.time() + 5
        os.utime(dst, (t, t))                                  # más nuevo que el original
        v['recalc'] = {'IND': dst}
        time.sleep(1.1)                                        # el id de versión va al segundo
        return v

    def test_usa_el_recalculo_anterior_que_sigue_valiendo(self):
        h16 = lambda: (self.w._values_override('IND', 'PRICING')[0] or {}).get('H16')
        e1 = self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I3', 'content': 1100.0}], label='usuario')
        self._recalculo_falso('r1', 111.0)
        e2 = self.w.edit('Dimensionamiento', [{'code': 'IND', 'addr': 'I3', 'content': 1155.0}], label='paquete')
        self._recalculo_falso('r2', 222.0)
        self.assertEqual(h16(), 222.0)
        self.w.revert(e2['id'])                                  # el recálculo r2 trae e2: ya no vale
        self.assertEqual(h16(), 111.0)
        self.assertIn('IND', self.w.codigos_pendientes())
        self.w.revert(e1['id'])                                  # sin ediciones: valores del original
        self.assertIsNone(self.w.recalc_vigente('IND'))
        self.assertIsNone(h16())


class ApiTests(Base):
    def test_rutas(self):
        import asyncio
        import json
        from fastapi import HTTPException
        from app import server

        class Req:                                             # lo mínimo de fastapi.Request que usan las rutas
            def __init__(self, body):
                self._b = json.dumps(body).encode()

            async def body(self):
                return self._b

            async def json(self):
                return json.loads(self._b)
        rutas = set(server.app.openapi()['paths'])               # FastAPI 0.165 anida el router incluido
        self.assertTrue({'/api/paquete', '/api/paquete/ejecutar', '/api/paquete/reporte'} <= rutas)
        with patch.object(server, 'WS', self.w):
            cat = P.paquete_catalogo()
            self.assertEqual(cat['mdcs'][0]['code'], 'IND')
            self.assertAlmostEqual(cat['mdcs'][0]['precio'], sum(TOTALES))
            self.assertTrue(cat['anexo'])
            pr = asyncio.run(P.paquete_previsualizar(Req({'margen': {'modo': 'fijar', 'valor': 0.25}})))
            self.assertEqual(pr['bloqueos'], [])
            with self.assertRaises(HTTPException) as cm:
                asyncio.run(P.paquete_previsualizar(Req({'margen': {'modo': 'fijar'}})))
            self.assertEqual(cm.exception.status_code, 400)
            with self.assertRaises(HTTPException) as cm:
                P.paquete_reporte('../x')
            self.assertEqual(cm.exception.status_code, 400)
            with self.assertRaises(HTTPException) as cm:
                P.paquete_registro('nada')
            self.assertEqual(cm.exception.status_code, 404)


# ---------------------------------------------------------------------- de punta a punta con Excel real
def crear_mdc_formulas(ruta):
    """Precio = coste / (1 − margen − impuestos), con el coste = suma de sueldos de la LS (como el MdC)."""
    wb = openpyxl.Workbook()
    d = wb.active
    d.title = 'DASHBOARD'
    d['D6'], d['C19'] = M0, 'MARGEN'
    for i in range(1, 11):
        d[f'C{8 + i}'] = M0
    c = wb.create_sheet('CONFIGURATION')
    c['C79'] = TAX
    for i in range(1, 11):
        c[f'C{85 + i}'] = TAXLS
    dim = wb.create_sheet('Dimensionamiento')
    for r in range(3, 30):
        dim[f'F{r}'], dim[f'I{r}'], dim[f'S{r}'] = 2, 1000.0, 2
    p = wb.create_sheet('PRICING')
    p['H16'] = '=SUM(Dimensionamiento!I3:I24)*12/(1-DASHBOARD!C9-CONFIGURATION!C79-CONFIGURATION!C86)'
    p['H17'] = '=SUM(Dimensionamiento!I25:I29)*12/(1-DASHBOARD!C10-CONFIGURATION!C79-CONFIGURATION!C87)'
    for i in range(3, 11):
        p[f'H{15 + i}'] = 0
    p['H27'] = '=SUM(H16:H25)'
    for k, r in enumerate(FILAS):
        p[f'B{120 + k}'] = f"='LS{ls_de(r)}'!F{r}"
        p[f'D{120 + k}'] = f'Perfil {r}'
    s = wb.create_sheet('02_Servicios')
    for r in FILAS:
        s[f'A{r}'], s[f'D{r}'], s[f'E{r}'] = 'Servicios', f'RFP-{r:02d}', f'Perfil {r}'
        s[f'H{r}'] = f'=PRICING!$H${15 + ls_de(r)}/1000'
        s[f'I{r}'] = 0.1
        s[f'J{r}'] = f'=H{r}*(1-I{r})'
    wb.save(ruta)


@unittest.skipUnless(Workspace.excel_disponible(), 'requiere Microsoft Excel (Windows)')
class ExcelTests(unittest.TestCase):
    def test_sueldos_mas_mantener_precio_con_recalculo_real(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            (root / 'originales').mkdir()
            crudo = root / 'crudo.xlsx'
            crear_mdc_formulas(crudo)
            import pythoncom
            pythoncom.CoInitialize()
            xl = Workspace._excel_app()
            try:                                                   # el original, guardado por Excel (con valores)
                Workspace._recalc_excel(str(crudo), str(root / 'originales' / IND), xl)
            finally:
                xl.Quit()
            wb = openpyxl.load_workbook(root / 'originales' / IND, data_only=True)
            wa = openpyxl.Workbook()
            wa.active.title = '01_Cobertura'
            s = wa.create_sheet('02_Servicios')
            for r in FILAS:                                        # el Anexo arranca igual al MdC
                for col in 'ADEHIJ':
                    s[f'{col}{r}'] = wb['02_Servicios'][f'{col}{r}'].value
            for h in ('03_Bloques', '04_Combinaciones', '05_Integral'):
                wa.create_sheet(h)
            dot = wa.create_sheet('08_Dotacion')
            for r in FILAS:
                dot[f'A{r}'] = f'RFP-{r:02d}'
            wa.save(root / 'originales' / ANEXO)
            w = Workspace(str(root))
            with patch.dict(os.environ, {'MDC_WORKERS': '1'}):
                w._index()
            p0 = P.precio_vigente(w, 'IND')
            paq = P.Paquetes()
            with patch.object(Workspace, 'soffice_path', return_value=None):
                paq.ejecutar(w, {'nombre': 'Sueldos +10 % LS1, mismo precio',
                                 'palancas': [{'id': 'sueldos', 'pct': 10, 'ls': [1]}],
                                 'margen': {'modo': 'objetivo', 'tipo': 'variacion', 'variacion': 0}})
                rec = esperar(paq)['resultado']
            self.assertIsNone(rec['error'], rec['avisos'])
            self.assertTrue(rec['confirmado'])
            self.assertEqual(w.codigos_pendientes(), [])
            # el precio REAL (recalculado por Excel) quedó igual al de antes; el margen bajó para absorber el sueldo
            self.assertAlmostEqual(P.precio_vigente(w, 'IND'), p0, delta=1e-6 * p0)
            self.assertLess(P.margenes_vigentes(w, 'IND')[0], M0)
            # el Anexo tiene los fees reales del MdC
            ax = openpyxl.load_workbook(root / 'originales' / ANEXO, data_only=True)['02_Servicios']
            mdc = P._vigente(w, 'IND', '02_Servicios', 'H8')
            self.assertAlmostEqual(ax['H8'].value, mdc, places=6)
            self.assertAlmostEqual(ax['J8'].value, mdc * 0.9, places=6)


if __name__ == '__main__':
    unittest.main()
