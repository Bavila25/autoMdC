"""Pantalla previa: el proyecto (este espacio de trabajo) con sus archivos, y crear MdC nuevos.

- El proyecto es la carpeta del workspace: sus MdC (`originales/`), los retirados (`originales/_retirados/`), el
  registro de cambios, las versiones guardadas y los Anexo 7 generados. Su nombre y nota van en `proyecto.json`.
- «Crear MdC nuevo» parte de un MdC del proyecto (mismo motor, mismas reglas):
    · copia → copia exacta del archivo base;
    · cero  → los insumos quedan en 0 (FTE y curva mensual de Dimensionamiento; cantidades, transición y costos
              únicos de Costos Relacionados). Sueldos, precios unitarios y TODAS las fórmulas se conservan.
              Se escribe con la edición quirúrgica de xlsx_io (no se pierden gráficos ni formatos). Los valores
              guardados siguen siendo los del base hasta que se recalcule: Excel lo hace al abrirlo
              (fullCalcOnLoad) y en la app, «Guardar versión» + «Recalcular».
  El MdC nuevo queda en `originales/` con su escenario en `mdcs.json` (N_<NOMBRE> o el rol del Anexo elegido) y el
  origen en `creados.json`; después se relee el proyecto.

Rescatado de la vista «Proyecto y archivos» de otra copia de MdC Studio (RESCATE_VISTA_GESTION_PROYECTOS.md) y
adaptado a esta versión: códigos Ver2.0 (IND es el Independiente), nombres cortos de servicio, retirados en
`originales/_retirados/`, recálculo con LibreOffice en lugar de Excel y vista Archivos en lugar de «MdC en revisión».
"""
import datetime
import os
import re
import shutil
import unicodedata

import openpyxl

from . import archivos as AR
from . import xlsx_io
from .model import FALLBACK_COLORS, KNOWN

NOMBRE_DEFECTO = 'BBVA Perú 2027-2031'
ALIAS = {'IND': 'Indep', 'BLQ': 'Bloques', 'B12': 'EU+Can', 'B13': 'EU+Inf', 'B23': 'Can+Inf', 'T123': 'Integral',
         'IND_1': 'Indep 1.0'}
HOJA_ANEXO = {'IND': '02_Servicios', 'IND_1': '02_Servicios (Ver1.0)', 'BLQ': '03_Bloques',
              'B12': '04_Combinaciones · filas 8-17', 'B13': '04_Combinaciones · filas 18-48',
              'B23': '04_Combinaciones · filas 49-77', 'T123': '05_Integral'}
ROLES = ['IND', 'BLQ', 'B12', 'B13', 'B23', 'T123']
# Insumos que «desde cero» deja en 0 (solo datos fijos numéricos; las fórmulas no se tocan). Plantilla MdC v4.0-2.
CERO = {'Dimensionamiento': (range(3, 80), ['F', 'H'] + [None]),          # None = columnas S..CC (curva mensual)
        'Costos Relacionados': (range(7, 228), ['L', 'M', 'N', 'O', 'P', 'U', 'V', 'W', 'X'])}


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def _slug(t, n=40):
    t = unicodedata.normalize('NFKD', str(t))
    t = ''.join(ch for ch in t if not unicodedata.combining(ch))
    return re.sub(r'[^A-Za-z0-9]+', '_', t).strip('_')[:n] or 'x'


def _col(i):
    s = ''
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _mb(n):
    return round(n / (1 << 20), 1)


class Proyecto:
    def __init__(self, ws):
        self.ws = ws

    # ------------------------------------------------------------------ datos del proyecto
    def _meta(self):
        return self.ws._load_json('proyecto.json', {}) or {}

    def _creados(self):
        return self.ws._load_json('creados.json', {}) or {}

    def guardar(self, nombre=None, nota=None):
        m = self._meta()
        if nombre is not None:
            nombre = str(nombre).strip()
            if not nombre:
                raise ValueError('El proyecto necesita un nombre')
            m['nombre'] = nombre[:80]
        if nota is not None:
            m['nota'] = str(nota)[:500]
        self.ws._save_json('proyecto.json', m)
        return self.info()

    def info(self):
        w = self.ws
        lst = AR.listar(w)
        creados = self._creados()
        archivos = []
        for a in lst['archivos']:
            code = a.get('code')
            c = creados.get(a['file'])
            estado = 'leído' if code else ('pendiente de leer' if a['tipo'] == 'mdc' else
                                            {'anexo': 'Anexo 7', 'otro': 'libro de apoyo'}.get(a['tipo'], a['tipo']))
            archivos.append({
                'file': a['file'], 'mb': _mb(a['bytes']), 'fecha': a['modificado'], 'tipo': a['tipo'],
                'code': code, 'label': ALIAS.get(code, a.get('name') or code) if code else None,
                'color': a.get('color'), 'cambios': a.get('registro', 0), 'estado': estado,
                'otro': a.get('motivo') if not code else '',
                'hoja_anexo': HOJA_ANEXO.get(code) if code else None,
                'origen': ({'tipo': 'creado', 'base': c.get('base'), 'modo': c.get('modo'), 'fecha': c.get('creado'),
                            'nota': c.get('nota'), 'recalculado': c.get('recalculado')} if c else {'tipo': 'original'}),
            })
        for a in lst.get('comparar', []):                 # versiones para comparar (originales/_comparar)
            archivos.append({'file': a['file'], 'mb': _mb(a['bytes']), 'fecha': a['modificado'], 'tipo': a['tipo'],
                             'code': None, 'label': None, 'color': '#64748b', 'cambios': 0, 'comparar': True,
                             'escenario': a.get('escenario'), 'estado': 'para comparar', 'otro': '',
                             'hoja_anexo': None, 'origen': {'tipo': 'comparar'}})
        retirados = []
        ret = os.path.join(w.orig_dir, AR.RETIRADOS)
        solo_copia = AR.unicas(w)
        if os.path.isdir(ret):
            for lote in sorted(os.listdir(ret), reverse=True):
                d = os.path.join(ret, lote)
                if not os.path.isdir(d):
                    continue
                for f in sorted(os.listdir(d)):
                    p = os.path.join(d, f)
                    st = os.stat(p)
                    retirados.append({'file': f, 'lote': lote, 'ruta': f'{lote}/{f}', 'mb': _mb(st.st_size),
                                      'unica': f'{lote}/{f}' in solo_copia,
                                      'fecha': datetime.datetime.fromtimestamp(st.st_mtime).isoformat(timespec='seconds')})
        anexos = sum(1 for f in os.listdir(w.out_dir) if f.startswith('anexo_')) if os.path.isdir(w.out_dir) else 0
        m = self._meta()
        usados = {a['code'] for a in archivos if a.get('code')}
        pendiente = any(a['tipo'] == 'mdc' and not a['code'] and not a.get('comparar') for a in archivos)
        return {
            'proyecto': {'nombre': m.get('nombre') or NOMBRE_DEFECTO, 'nota': m.get('nota', ''), 'carpeta': w.root,
                         'mdc': sum(1 for a in archivos if a['tipo'] == 'mdc' and not a.get('comparar')), 'archivos': len(archivos),
                         'retirados': len(retirados), 'cambios': len(w.journal),
                         'celdas': sum(len(e['cells']) for e in w.journal), 'versiones': len(w.versions),
                         'anexos': anexos, 'listo': bool(w.ready), 'indexando': w.index_job.running,
                         'pendiente': pendiente, 'completo': lst['completo']},
            'archivos': archivos, 'retirados': retirados,
            'roles': [{'code': c, 'label': ALIAS[c], 'hoja': HOJA_ANEXO[c], 'libre': c not in usados} for c in ROLES],
            'libreoffice': w.puede_recalcular(),
        }

    # ------------------------------------------------------------------ crear MdC
    def crear(self, nombre, base, modo='copia', code=None, nota=''):
        w = self.ws
        nombre = str(nombre or '').strip()
        if not nombre:
            raise ValueError('Ponga un nombre al MdC nuevo')
        if w.index_job.running or w.recalc_job.running:
            raise ValueError('Se están leyendo o recalculando los MdC: espere a que termine y vuelva a intentar.')
        mdcs = {m['file']: m for m in w.mdcs}
        if base not in mdcs:
            raise ValueError('Elija un MdC base del proyecto')
        if modo not in ('copia', 'cero'):
            raise ValueError('Modo no válido')
        src = os.path.join(w.orig_dir, base)
        names = set(xlsx_io.sheet_xml_paths(src))
        if not {'PRICING', 'Dimensionamiento'} <= names:
            raise ValueError(f'«{base}» no es un MdC (no tiene PRICING y Dimensionamiento)')
        archivo = f'MdC_{_slug(nombre, 60)}' + os.path.splitext(base)[1]
        dst = os.path.join(w.orig_dir, archivo)
        if os.path.exists(dst):
            raise ValueError(f'Ya existe {archivo}: use otro nombre')
        # escenario: un rol del Anexo libre, o un código nuevo N_<NOMBRE>
        en_uso = {m['code'] for m in w.mdcs}
        code = (code or '').strip()
        if code:
            if code not in ROLES:
                raise ValueError('Rol del Anexo no válido')
            if code in en_uso:
                raise ValueError(f'El rol {ALIAS[code]} ({code}) ya lo tiene otro MdC del proyecto. Retírelo primero '
                                 '(vista Archivos → Retirar) o cree el MdC sin rol.')
        else:
            code = 'N_' + _slug(nombre, 12).upper().rstrip('_')
            base_code, i = code, 2
            while code in en_uso:
                code, i = f'{base_code}{i}', i + 1
        celdas = 0
        try:
            if modo == 'cero':
                edits, translated = self._edits_cero(src)
                celdas = sum(len(v) for v in edits.values())
                xlsx_io.write_package(src, dst + '.creando', edits, translated)
                os.replace(dst + '.creando', dst)
            else:
                shutil.copy2(src, dst)
        except Exception:
            for p in (dst + '.creando', dst):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except OSError:
                        pass
            raise
        # escenario en mdcs.json (manda sobre el reconocimiento por nombre)
        cfg = [m for m in (w._load_json('mdcs.json', []) or []) if m.get('file') != archivo]
        known = next((k for k in KNOWN if k[1] == code), None)
        usados_col = {m.get('color') for m in cfg}
        color = known[3] if known else next((c for c in FALLBACK_COLORS if c not in usados_col), FALLBACK_COLORS[0])
        cfg.append({'file': archivo, 'code': code, 'name': known[2] if known else nombre[:60], 'color': color})
        w._save_json('mdcs.json', cfg)
        creados = self._creados()
        creados[archivo] = {'code': code, 'nombre': nombre, 'base': base, 'modo': modo, 'creado': _now(), 'nota': nota,
                            'celdas_en_cero': celdas, 'recalculado': modo == 'copia'}
        w._save_json('creados.json', creados)
        w.reload()                                       # el MdC nuevo aparece al terminar de leer
        return {'ok': True, 'file': archivo, 'code': code, 'modo': modo, 'celdas_en_cero': celdas,
                'recalculado': creados[archivo]['recalculado'], 'releyendo': True}

    @staticmethod
    def _edits_cero(path):
        """Datos fijos numéricos de los insumos -> 0, y las fórmulas de esas hojas (para expandir las compartidas)."""
        wb = openpyxl.load_workbook(path, read_only=True)
        edits, translated = {}, {}
        for sheet, (rows, cols) in CERO.items():
            if sheet not in wb.sheetnames:
                continue
            ws = wb[sheet]
            want = set()
            for c in cols:
                if c is None:
                    want.update(_col(i) for i in range(19, 82))      # S..CC
                else:
                    want.add(c)
            ed, tr = {}, {}
            cr = sheet == 'Costos Relacionados'
            for r_i, row in enumerate(ws.iter_rows(values_only=True), 1):
                for c_i, v in enumerate(row, 1):
                    if v is None:
                        continue
                    v = getattr(v, 'text', v)
                    a, col = f'{_col(c_i)}{r_i}', _col(c_i)
                    if isinstance(v, str) and v.startswith('='):
                        tr[a] = v
                        if r_i not in rows or not cr:
                            continue
                        # cantidades escritas como fórmula constante: L = «=8*1.2» (sin referencias) -> 0
                        if col in want and not re.search(r'[A-Za-z]', v[1:]):
                            ed[a] = 0
                        # cantidad metida en el costo mensual: S = «=J163*3» -> «=J163*0» (se conserva el precio J)
                        elif col == 'S':
                            m = re.fullmatch(r'=\+?\$?J\$?(\d+)\*([\d.]+)', v.replace(' ', ''))
                            if m and float(m.group(2)) != 0:
                                ed[a] = f'=J{m.group(1)}*0'
                    elif r_i in rows and (col in want or (cr and col == 'T')) and isinstance(v, (int, float)) \
                            and not isinstance(v, bool) and v != 0:
                        ed[a] = 0
            edits[sheet], translated[sheet] = ed, tr
        wb.close()
        return edits, translated
