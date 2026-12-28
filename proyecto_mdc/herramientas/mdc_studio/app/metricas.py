"""Tiempos de uso real de MdC Studio: cuánto tarda cada acción cuando el equipo trabaja (para decidir qué optimizar).

- Una línea por acción en <carpeta de trabajo>/metricas/AAAA-MM-DD.jsonl: fecha, acción, segundos, quién y si salió
  bien. Nunca contenidos de celdas, nombres de hoja ni parámetros del pedido: solo la ruta de la API (su plantilla,
  p. ej. /api/registro/{eid}/revertir).
- Pedidos de la web (middleware en server.py) y tareas en segundo plano (recálculo, descargas, libro único…), que
  se miden de punta a punta con tarea(): su pedido responde al instante y el tiempo real es el de la tarea.
- Las consultas de estado que la página hace cada 1–2,5 s no se anotan (serían la mayoría y no dicen nada).
- Se guardan 60 días. Si algo falla al anotar, la app sigue: medir nunca debe trabar ni romper una acción.
"""
import datetime
import json
import os
import threading
import time

DIAS_GUARDADOS = 60
_carpeta = None
_lock = threading.Lock()

# ruta de la API -> nombre para la persona (lo que no está aquí se muestra con su ruta)
NOMBRES = {
    'POST /api/editar': 'Editar celdas',
    'GET /api/hoja': 'Abrir hoja',
    'GET /api/bloque': 'Cargar celdas (desplazar la hoja)',
    'GET /api/celda': 'Ver una celda (inspector)',
    'GET /api/formato': 'Colores y comentarios de la hoja',
    'GET /api/diferencias': 'Diferencias entre MdC',
    'POST /api/dependencias': 'Ver lo ligado',
    'GET /api/impacto': 'Impacto del último cambio',
    'POST /api/guardar': 'Guardar versión',
    'POST /api/recalcular': 'Pedir recálculo',
    'POST /api/registro/{eid}/revertir': 'Deshacer un cambio',
    'POST /api/registro/rehacer': 'Rehacer',
    'GET /api/registro': 'Abrir el registro de cambios',
    'POST /api/notas': 'Notas y colores',
    'GET /api/lado/diferencias': 'Comparar lado a lado',
    'GET /api/visor/bloque': 'Panel derecho: cargar celdas',
    'GET /api/visor/hojas': 'Panel derecho: abrir libro',
    'GET /api/visor/formato': 'Panel derecho: colores',
    'POST /api/visor/editar': 'Panel derecho: editar (Anexo)',
    'POST /api/visor/guardar': 'Guardar en el Anexo',
    'POST /api/anexo-vivo/actualizar': 'Actualizar bloques del Anexo',
    'POST /api/archivos/subir': 'Subir archivos',
    'POST /api/archivos/previa': 'Revisar archivo antes de subir',
    'GET /api/archivos': 'Ver archivos',
    'POST /api/proyectos/abrir': 'Abrir proyecto',
    'POST /api/descargar/preparar': 'Pedir descarga',
    'GET /api/descargar/archivo': 'Bajar descarga',
    'GET /api/guardar/descargar': 'Bajar versión (.zip)',
    'POST /api/comparar/mdc': 'Pedir «Comparar» A contra B',
    'POST /api/comparar/dimensionado': 'Comparar Dimensionado',
    'POST /api/sim/aplicar-margen': 'Simulador: aplicar margen',
    'POST /api/sim/escenario/simular': 'Simulador: simular escenario',
    'POST /api/sim/escenario/aplicar': 'Simulador: aplicar escenario',
    'GET /api/sim/contexto': 'Simulador: abrir',
    'POST /api/mdc/crear': 'Crear MdC nuevo',
    'POST /api/abrir-excel': 'Abrir en Excel',
    'POST /api/traer/previa': 'Traer fórmulas: vista previa',
    'POST /api/traer/aplicar': 'Traer fórmulas: aplicar',
    'POST /api/paquete/previsualizar': 'Cambios automáticos: vista previa',
    'POST /api/consolidado/exportar': 'Pedir libro único',
    'GET /': 'Abrir la app',
    'GET /api/proyectos': 'Lista de proyectos',
    'GET /api/proyecto': 'Datos del proyecto',
    'POST /api/proyecto': 'Guardar datos del proyecto',
    'GET /api/comparar/fuentes': 'Abrir «Comparar»',
    'GET /api/control': 'Control de salida', 'POST /api/control/corregir': 'Control de salida: corregir', 'GET /api/control/reporte': 'Control de salida: reporte',
    'GET /api/descargas': 'Ver descargas',
    'GET /api/visor/libros': 'Panel derecho: lista de libros',
    'POST /api/traer/hojas': 'Traer fórmulas: abrir libro',
    'POST /api/consolidado/aplicar': 'Libro único: traer los cambios',
    'GET /api/rondas/informe': 'Comparativa de rondas: abrir informe',
    'GET /api/rondas/excel': 'Comparativa de rondas: informe Excel',
    'POST /api/archivos/retirar': 'Retirar archivo',
    'POST /api/archivos/eliminar': 'Eliminar archivo',
    'POST /api/proyectos/eliminar': 'Eliminar proyecto',
}

# consultas periódicas de la página: no se anotan
RUIDO = ('/static/', '/favicon')
RUIDO_FIN = ('/estado', '/tarea')
RUIDO_EXACTO = {'/api/estado', '/api/auto-recalc', '/api/anexo-vivo', '/api/usuarios', '/api/libro/estado',
                '/api/metricas', '/api/consolidado/rapida'}       # esta pantalla y la barra de edición rápida


def configurar(carpeta_trabajo):
    """Carpeta de trabajo de la app (la que tiene proyectos/): las métricas van en metricas/, aparte de los proyectos."""
    global _carpeta
    try:
        c = os.path.join(carpeta_trabajo, 'metricas')
        os.makedirs(c, exist_ok=True)
        _carpeta = c
        _podar()
    except OSError as e:
        print('métricas desactivadas:', e)
        _carpeta = None


def _podar():
    limite = (datetime.date.today() - datetime.timedelta(days=DIAS_GUARDADOS)).isoformat()
    for f in os.listdir(_carpeta):
        if f.endswith('.jsonl') and f[:10] < limite:
            try:
                os.remove(os.path.join(_carpeta, f))
            except OSError:
                pass


def ruido(metodo, ruta):
    return metodo == 'OPTIONS' or ruta.startswith(RUIDO) or ruta in RUIDO_EXACTO or (metodo == 'GET' and ruta.endswith(RUIDO_FIN))


def anotar(accion, seg, usuario=None, ok=True, tipo='pedido'):
    """Una acción medida. Nunca lanza: medir no puede romper la acción."""
    if _carpeta is None:
        return
    ahora = datetime.datetime.now()
    linea = json.dumps({'t': ahora.isoformat(timespec='seconds'), 'a': accion, 's': round(seg, 3),
                        'u': _corto(usuario), 'ok': bool(ok), 'k': tipo}, ensure_ascii=False)
    try:
        with _lock, open(os.path.join(_carpeta, ahora.date().isoformat() + '.jsonl'), 'a', encoding='utf-8') as fh:
            fh.write(linea + '\n')
    except OSError:
        pass


def _corto(usuario):
    return (usuario or '').replace(' (anfitrión)', '') or None


def accion_de_pedido(metodo, ruta):
    return NOMBRES.get(f'{metodo} {ruta}', f'{metodo} {ruta}')


def tarea(nombre, fn):
    """fn medida de punta a punta, para pasarla a threading.Thread(target=…). Toma el usuario AHORA (en el pedido que
    la lanza): el hilo nuevo no hereda quién la pidió."""
    from .acceso import USUARIO
    quien = USUARIO.get()

    def medida(*a, **k):
        t0, ok = time.perf_counter(), False
        try:
            r = fn(*a, **k)
            ok = True
            return r
        finally:
            anotar(nombre, time.perf_counter() - t0, quien, ok, 'tarea')
    return medida


# ---------------------------------------------------------------------- resumen para la pantalla
def _percentil(xs, p):
    if not xs:
        return None
    k = (len(xs) - 1) * p
    i = int(k)
    return xs[i] if i + 1 >= len(xs) else xs[i] + (xs[i + 1] - xs[i]) * (k - i)


def leer(dias=7):
    if _carpeta is None:
        return []
    desde = (datetime.date.today() - datetime.timedelta(days=max(1, dias) - 1)).isoformat()
    out = []
    for f in sorted(os.listdir(_carpeta)):
        if not f.endswith('.jsonl') or f[:10] < desde:
            continue
        try:
            with open(os.path.join(_carpeta, f), encoding='utf-8') as fh:
                for l in fh:
                    try:
                        out.append(json.loads(l))
                    except ValueError:
                        pass
        except OSError:
            pass
    return out


def resumen(dias=7):
    """-> {'acciones': [{accion, tipo, n, mediana, p90, max, total, errores}], 'lentas': [...], 'por_dia': {...},
    'personas': n, 'dias': dias} con las acciones de más tiempo total primero (donde más se espera)."""
    ev = leer(dias)
    grupos = {}
    for e in ev:
        grupos.setdefault((e['a'], e.get('k', 'pedido')), []).append(e)
    acciones = []
    for (a, k), es in grupos.items():
        xs = sorted(x['s'] for x in es)
        acciones.append({'accion': a, 'tipo': k, 'n': len(xs), 'mediana': round(_percentil(xs, .5), 3),
                         'p90': round(_percentil(xs, .9), 3), 'max': xs[-1], 'total': round(sum(xs), 3),
                         'errores': sum(1 for x in es if not x.get('ok', True))})
    acciones.sort(key=lambda x: -x['total'])
    lentas = sorted(ev, key=lambda x: -x['s'])[:15]
    por_dia = {}
    for e in ev:
        d = por_dia.setdefault(e['t'][:10], {'acciones': 0, 'segundos': 0.0})
        d['acciones'] += 1
        d['segundos'] = round(d['segundos'] + e['s'], 1)
    return {'dias': dias, 'eventos': len(ev), 'personas': len({e.get('u') for e in ev if e.get('u')}),
            'acciones': acciones, 'lentas': lentas, 'por_dia': dict(sorted(por_dia.items()))}
