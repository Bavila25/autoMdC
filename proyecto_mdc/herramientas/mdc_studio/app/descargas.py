"""Descargar los MdC y el Anexo con las ediciones, ya recalculados con Excel (listos para entregar).

- Cada archivo es el mismo libro que se subió, guardado por Excel: mismo formato, hojas, gráficos, vínculos y macros,
  con las ediciones escritas y TODOS los valores al día (no hace falta abrirlo para que recalcule).
- MdC sin ediciones: el original tal cual.
- MdC con ediciones: si el recálculo de la app (con Excel) ya cubre todas las ediciones, se usa ese archivo; si no, se
  recalculan primero (el mismo recálculo de la app: sus valores también quedan al día).
- Anexo: si la app lo cambió, se recalcula con Excel (columna G, «OK» de la columna R, 01_Cobertura).
- Sin Excel (p. ej. Mac o Linux): se entrega la copia con las ediciones y Excel recalcula al abrirla (se avisa).
- Nombres: el usuario puede cambiar el de cada archivo y el del .zip (ver nombres_salida). Si cambia el de un MdC, los
  vínculos de los otros archivos descargados que lo leían apuntan al nombre nuevo.
LibreOffice no se usa para lo que se descarga: al guardar cambia el formato del libro.
"""
import datetime
import os
import shutil
import threading
import time
import zipfile

from . import metricas
from .model import copiar_liviano
from .nombres_salida import planificar, reapuntar_vinculos, nombre_seguro


class Descargas:
    def __init__(self):
        self.lock = threading.Lock()
        self.job = {'running': False, 'fase': '', 'msg': '', 'error': None, 'archivo': None, 'avisos': [], 'lote': None}
        self.w = None

    def estado(self):
        e = dict(self.job)
        w = self.w
        if w is not None and e['running'] and e['fase'] == 'recalculando' and w.recalc_job.running:
            r = w.recalc_job.as_dict()
            e.update(pct=r['pct'], eta=r['eta'], items=r['items'])
        e.pop('ruta', None)
        e.pop('reporte', None)
        return e

    def ruta(self, lote, cual='ruta'):
        """cual: 'ruta' (el archivo o el .zip) o 'reporte' (el del control, cuando baja aparte)."""
        j = self.job
        if j['running'] or j.get('lote') != lote or not j.get(cual) or not os.path.exists(j[cual]):
            return None
        return j[cual]

    def iniciar(self, w, ids, anexo_nombre, al_recalcular=None, nombres=None, zip_nombre=None):
        """ids: 'mdc:<código>' y/o 'anexo'. al_recalcular(w, códigos): lo que hace la app tras recalcular (Anexo vivo).
        nombres: {id: nombre del archivo descargado}; zip_nombre: el del .zip si van varios (vacío = los de siempre)."""
        pedidos = list(dict.fromkeys(x for x in ids if x))
        if not pedidos:
            raise ValueError('Elija al menos un archivo.')
        for i in pedidos:
            if not ((i.startswith('mdc:') and i[4:] in w.codes) or (i == 'anexo' and anexo_nombre)):
                raise ValueError(f'Archivo desconocido: {i}')
        with self.lock:
            if self.job['running']:
                raise RuntimeError('Ya se está preparando una descarga; espere a que termine.')
            self.w = w
            self.job = {'running': True, 'fase': 'preparando', 'msg': 'Preparando…', 'error': None, 'archivo': None,
                        'avisos': [], 'lote': datetime.datetime.now().strftime('%Y%m%d_%H%M%S'), 'control': None}
        threading.Thread(target=metricas.tarea('Descargar: armar los archivos', self._correr), args=(w, pedidos, anexo_nombre, al_recalcular, nombres or {}, zip_nombre), daemon=True).start()

    # ------------------------------------------------------------------ armado
    def _correr(self, w, pedidos, anexo_nombre, al_recalcular, nombres=None, zip_nombre=None):
        j = self.job
        try:
            codes = [i[4:] for i in pedidos if i.startswith('mdc:')]
            con_cambios = [c for c in codes if w.ediciones(c)]
            motor = w.recalculador()                         # 'Excel', 'LibreOffice' o None
            excel = motor == 'Excel' or w.excel_disponible()
            if not excel and con_cambios:
                j['avisos'].append('Este equipo no tiene Excel: los MdC van con las ediciones y Excel los recalcula al abrirlos.')
            # 1. recálculo de la app con Excel: cubre las ediciones y deja los valores de la app al día
            if motor == 'Excel' and (con_cambios or 'anexo' in pedidos):
                if w.recalc_job.running:
                    j['fase'], j['msg'] = 'esperando', 'Esperando que termine el recálculo en curso…'
                self._esperar_recalculo(w)
                pend = w.codigos_pendientes()
                if set(pend) & set(con_cambios) or ('anexo' in pedidos and pend):
                    j['fase'], j['msg'] = 'recalculando', f'Recalculando con Excel: {", ".join(pend)}'
                    w.recalc_parcial('Recálculo para descargar')
                    if w.recalc_job.error:
                        raise RuntimeError(f'El recálculo falló: {w.recalc_job.error}')
                    if al_recalcular:
                        al_recalcular(w, pend)               # p. ej. bloques del Anexo que esperaban el recálculo
            # 2. control de salida, ya con los valores recalculados (queda constancia en controles_salida.json)
            j['fase'], j['msg'] = 'controlando', 'Control de salida…'
            control = None
            try:
                from .control import controlar, publico
                control = controlar(w, codes, con_anexo='anexo' in pedidos, guardar=True, motivo='Descargar', completo=True)
                j['control'] = publico(control)
                cu = j['control']['cuenta']
                if cu['bloqueo']:
                    j['avisos'].append(f'Control de salida: {cu["bloqueo"]} bloqueo(s), la entrega no está validada.')
                elif cu['advertencia']:
                    j['avisos'].append(f'Control de salida: {cu["advertencia"]} advertencia(s) por revisar.')
            except Exception as e:  # noqa: BLE001 (el control no impide descargar; se avisa)
                j['avisos'].append(f'No se pudo correr el control de salida: {e}')
            # 3. archivos
            raiz = os.path.join(w.out_dir, '_descargas')
            d = os.path.join(raiz, j['lote'])
            os.makedirs(d, exist_ok=True)
            for viejo in sorted(os.listdir(raiz))[:-5]:      # solo las 5 últimas descargas
                shutil.rmtree(os.path.join(raiz, viejo), ignore_errors=True)
            hechos, xl = [], None
            try:
                for c in codes:
                    m = w.by_code(c)
                    dst = os.path.join(d, m['file'])
                    j['fase'], j['msg'] = 'armando', f'Armando {m["file"]}'
                    if c not in con_cambios:
                        copiar_liviano(m['path'], dst)        # sin ediciones: el original (enlace, sin gastar disco)
                    elif motor == 'Excel' and c not in w.codigos_pendientes() and w.recalc_vigente(c):
                        copiar_liviano(w.recalc_vigente(c), dst)
                    elif excel:                               # p. ej. con LibreOffice instalado: recalcular aparte con Excel
                        w.escribir_editado(m, dst + '.editado.xlsx')
                        j['fase'], j['msg'] = 'recalculando', f'Recalculando {c} con Excel'
                        xl = xl or self._excel()
                        w._recalc_excel(dst + '.editado.xlsx', dst, xl)
                        os.remove(dst + '.editado.xlsx')
                    else:
                        w.escribir_editado(m, dst)
                    hechos.append(('mdc:' + c, dst))
                if 'anexo' in pedidos:
                    from .visor import confirmar_anexo
                    confirmar_anexo(w)                        # lo editado a mano en el Anexo, escrito antes
                    src = os.path.join(w.orig_dir, anexo_nombre)
                    dst = os.path.join(d, anexo_nombre)
                    cambiado = bool(w._load_json('anexo_historial.json', []))
                    if excel and cambiado:
                        j['fase'], j['msg'] = 'recalculando', 'Recalculando el Anexo con Excel'
                        xl = xl or self._excel()
                        w._recalc_excel(src, dst, xl)
                    else:
                        copiar_liviano(src, dst)
                    hechos.append(('anexo', dst))
            finally:
                if xl is not None:
                    try:
                        xl.Quit()
                    except Exception:  # noqa: BLE001
                        pass
            # 4. nombres elegidos y vínculos entre los MdC relativos (misma carpeta); uno tal cual, varios en un zip
            finales, mapa = planificar([(i, os.path.basename(p)) for i, p in hechos], nombres)
            for c in getattr(w, 'codes', ()):                # los MdC del proyecto que no van en esta descarga
                f = w.by_code(c)['file']                     # también: se dejarán junto a los descargados
                mapa.setdefault(f.lower(), f)
            if mapa:
                j['fase'], j['msg'] = 'armando', 'Dejando los vínculos entre los MdC en la misma carpeta'
                n_arch = 0
                for i, p in hechos:
                    t = p + '.vinc'
                    if reapuntar_vinculos(p, t, mapa):   # escribe uno nuevo: el original (enlace duro) no se toca
                        os.replace(t, p)
                        n_arch += 1
                if n_arch:
                    j['avisos'].append(f'Vínculos entre los MdC sin rutas de SharePoint ni de otra carpeta (buscan '
                                       f'el archivo junto a ellos) en {n_arch} archivo{"s" if n_arch > 1 else ""}.')
            # 5. si el control no salió validado: su reporte, en un libro APARTE (los MdC quedan como la entrada)
            reporte = None
            if control and control['estado'] != 'validado':
                try:
                    from .control import reporte_xlsx
                    reporte = os.path.join(d, f'Control_de_salida_{j["lote"]}.xlsx')
                    reporte_xlsx(control, reporte, {('anexo' if i == 'anexo' else i[4:]): finales[i] for i, _ in hechos})
                    j['avisos'].append(f'Reporte del control: {os.path.basename(reporte)}' + (' (va en el .zip).' if len(hechos) > 1 else ' (baja aparte).'))
                except Exception as e:  # noqa: BLE001
                    reporte = None
                    j['avisos'].append(f'No se pudo escribir el reporte del control: {e}')
            if len(hechos) == 1:                              # uno solo: tal cual (el reporte baja aparte)
                i, p = hechos[0]
                ruta = os.path.join(d, finales[i])
                if ruta != p:
                    os.replace(p, ruta)
            else:
                ruta = os.path.join(d, nombre_seguro(zip_nombre, f'MdC_editados_{j["lote"]}.zip'))
                with zipfile.ZipFile(ruta, 'w', zipfile.ZIP_STORED) as zf:    # los xlsx ya vienen comprimidos
                    for i, p in hechos:
                        zf.write(p, finales[i])
                    if reporte:
                        zf.write(reporte, os.path.basename(reporte))
                for _, p in hechos + ([('', reporte)] if reporte else []):   # ya están en el zip: no duplicar en disco
                    try:
                        os.remove(p)
                    except OSError:
                        pass
            if reporte and len(hechos) == 1:
                j.update(reporte=reporte, reporte_archivo=os.path.basename(reporte))
            j.update(ruta=ruta, archivo=os.path.basename(ruta), fase='listo',
                     msg=f'Listo: {len(hechos)} archivo{"s" if len(hechos) > 1 else ""}')
        except Exception as e:  # noqa: BLE001 (se muestra en el diálogo)
            j.update(error=str(e), fase='error', msg='No se pudo preparar la descarga')
        finally:
            j['running'] = False

    @staticmethod
    def _esperar_recalculo(w, maximo=3600):
        t0 = time.time()
        while w.recalc_job.running and time.time() - t0 < maximo:
            time.sleep(1)

    @staticmethod
    def _excel():
        import pythoncom
        pythoncom.CoInitialize()
        from .model import Workspace
        return Workspace._excel_app()
