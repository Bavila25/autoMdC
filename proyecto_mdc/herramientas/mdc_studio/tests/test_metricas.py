"""Tiempos de uso (app/metricas.py): se anotan pedidos y tareas sin contenidos, el resumen agrupa por acción y medir
nunca rompe una acción. Con una carpeta temporal; no toca los proyectos.

Correr desde herramientas/mdc_studio/:
    python -m pytest tests/test_metricas.py
"""
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import metricas  # noqa: E402
from app.acceso import USUARIO  # noqa: E402


class Metricas(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.addCleanup(setattr, metricas, '_carpeta', None)
        metricas.configurar(self.temp.name)

    def lineas(self):
        c = os.path.join(self.temp.name, 'metricas')
        return [json.loads(l) for f in os.listdir(c) for l in open(os.path.join(c, f), encoding='utf-8')]

    def test_anota_sin_contenidos_y_resume_por_accion(self):
        for s in (0.1, 0.2, 0.3, 4.0):
            metricas.anotar('Editar celdas', s, 'ana (anfitrión)')
        metricas.anotar('Recalcular', 60.0, None, ok=False, tipo='tarea')
        ls = self.lineas()
        self.assertEqual(set(ls[0]), {'t', 'a', 's', 'u', 'ok', 'k'})         # nada más: ni hojas ni celdas
        self.assertEqual(ls[0]['u'], 'ana')
        r = metricas.resumen(7)
        self.assertEqual((r['eventos'], r['personas']), (5, 1))
        rec, ed = r['acciones']                                              # más tiempo total primero
        self.assertEqual((rec['accion'], rec['tipo'], rec['errores']), ('Recalcular', 'tarea', 1))
        self.assertEqual((ed['n'], ed['mediana'], ed['max'], ed['total']), (4, 0.25, 4.0, 4.6))
        self.assertEqual(r['lentas'][0]['a'], 'Recalcular')

    def test_tarea_toma_quien_la_pidio_y_mide_aunque_falle(self):
        tok = USUARIO.set('luis')
        try:
            ok = metricas.tarea('Descargar', lambda x: x * 2)
            mal = metricas.tarea('Descargar', lambda: 1 / 0)
        finally:
            USUARIO.reset(tok)
        self.assertEqual(ok(21), 42)                                         # ya fuera del pedido, en otro hilo
        with self.assertRaises(ZeroDivisionError):
            mal()
        ls = self.lineas()
        self.assertEqual([(x['u'], x['ok'], x['k']) for x in ls], [('luis', True, 'tarea'), ('luis', False, 'tarea')])

    def test_consultas_periodicas_no_se_anotan(self):
        for m, r in (('GET', '/api/estado'), ('GET', '/static/app.js'), ('GET', '/api/libro/estado'),
                     ('GET', '/api/paquete/estado'), ('GET', '/api/rondas/tarea'), ('GET', '/api/metricas')):
            self.assertTrue(metricas.ruido(m, r), r)
        self.assertFalse(metricas.ruido('POST', '/api/editar'))
        self.assertEqual(metricas.accion_de_pedido('POST', '/api/guardar'), 'Guardar versión')
        self.assertEqual(metricas.accion_de_pedido('GET', '/api/otra'), 'GET /api/otra')

    def test_sin_carpeta_no_falla(self):
        metricas._carpeta = None
        metricas.anotar('Editar celdas', 1.0)                                # no lanza
        self.assertEqual(metricas.resumen(7)['eventos'], 0)


if __name__ == '__main__':
    unittest.main()
