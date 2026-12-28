"""Proyectos independientes; el workspace existente conserva el ID principal."""
import datetime
import json
import os
from pathlib import Path
import threading
import uuid


class CatalogoProyectos:
    def __init__(self, root):
        # sin resolve(): si se entra por un camino corto (unión C:\MdC_ws, ver iniciar.py) hay que conservarlo, o las
        # rutas vuelven a ser largas y los MdC de nombre largo pasan el límite de Windows
        self.root = Path(os.path.abspath(root))
        self.path = self.root / 'catalogo_proyectos.json'
        self.lock = threading.RLock()

    @staticmethod
    def _leer(path, default):
        try:
            return json.loads(path.read_text(encoding='utf-8'))
        except FileNotFoundError:
            return default

    def _datos(self):
        return self._leer(self.path, {'activo': 'principal', 'items': []})

    def _guardar(self, data):
        tmp = self.path.with_suffix('.tmp')
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
        os.replace(tmp, self.path)

    def carpeta(self, pid):
        if pid == 'principal':
            return self.root
        if not any(p['id'] == pid for p in self._datos()['items']):
            raise ValueError('Proyecto no encontrado')
        path = self.root / 'proyectos' / pid
        if path.resolve().parent != (self.root / 'proyectos').resolve():
            raise ValueError('ID de proyecto no válido')
        return path

    def activo(self):
        pid = self._datos().get('activo', 'principal')
        self.carpeta(pid)
        return pid

    def seleccionar(self, pid):
        with self.lock:
            self.carpeta(pid)
            data = self._datos()
            data['activo'] = pid
            self._guardar(data)

    def listar(self):
        with self.lock:
            data = self._datos()
            out = []
            for entry in [{'id': 'principal'}, *data['items']]:
                folder = self.carpeta(entry['id'])
                meta = self._leer(folder / 'proyecto.json', {})
                originals = folder / 'originales'
                n = sum(1 for f in originals.iterdir() if f.is_file() and f.suffix.lower() in ('.xlsx', '.xlsm') and not f.name.startswith('~$')) if originals.is_dir() else 0
                out.append({'id': entry['id'], 'nombre': meta.get('nombre') or entry.get('nombre') or 'BBVA Perú 2027-2031',
                            'nota': meta.get('nota', ''), 'carpeta': str(folder), 'mdc': n,
                            'activo': entry['id'] == data.get('activo', 'principal')})
            return out

    def crear(self, nombre, nota=''):
        nombre = str(nombre or '').strip()
        if not nombre:
            raise ValueError('Escriba un nombre para el nuevo proyecto')
        if len(nombre) > 80:
            raise ValueError('El nombre admite hasta 80 caracteres')
        with self.lock:
            if any(p['nombre'].casefold() == nombre.casefold() for p in self.listar()):
                raise ValueError('Ya existe un proyecto con ese nombre')
            pid = uuid.uuid4().hex
            folder = self.root / 'proyectos' / pid
            folder.mkdir(parents=True)
            for sub in ('originales', 'plantillas', 'salida'):
                (folder / sub).mkdir()
            meta = {'nombre': nombre, 'nota': str(nota or '')[:500],
                    'creado': datetime.datetime.now().isoformat(timespec='seconds')}
            (folder / 'proyecto.json').write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding='utf-8')
            data = self._datos()
            data['items'].append({'id': pid, 'nombre': nombre})
            self._guardar(data)
            return next(p for p in self.listar() if p['id'] == pid)

    def eliminar(self, pid, confirmar=''):
        """Borra de verdad un proyecto (su carpeta entera: MdC, registro, versiones, Anexos) y lo quita de la lista.
        No el principal (su carpeta contiene a los demás) ni el abierto. Hay que escribir ELIMINAR.
        -> {'nombre', 'bytes_liberados'}"""
        import shutil
        if pid == 'principal':
            raise ValueError('El proyecto principal no se puede eliminar: su carpeta contiene a los demás proyectos.')
        if str(confirmar or '').strip().upper() != 'ELIMINAR':
            raise ValueError('No se eliminó: hay que escribir ELIMINAR.')
        with self.lock:
            data = self._datos()
            item = next((p for p in data['items'] if p['id'] == pid), None)
            if item is None:
                raise ValueError('Proyecto no encontrado')
            if data.get('activo') == pid:
                raise ValueError('Ese proyecto está abierto: abra otro antes de eliminarlo.')
            folder = self.carpeta(pid)                   # valida que esté dentro de proyectos/
            nombre = (self._leer(folder / 'proyecto.json', {}) or {}).get('nombre') or item.get('nombre') or pid
            largo = lambda p: ('\\\\?\\' + os.path.abspath(p)) if os.name == 'nt' else str(p)   # rutas > 260
            total = 0
            if folder.is_dir():
                for raiz, _d, files in os.walk(largo(folder)):
                    for f in files:
                        try:
                            total += os.path.getsize(os.path.join(raiz, f))
                        except OSError:
                            pass
                shutil.rmtree(largo(folder), ignore_errors=True)
            if folder.exists():
                raise ValueError(f'No se pudo borrar todo «{nombre}»: quizá hay un archivo suyo abierto en Excel. '
                                 'Ciérrelo y vuelva a intentarlo.')
            data['items'] = [p for p in data['items'] if p['id'] != pid]
            self._guardar(data)
            return {'nombre': nombre, 'bytes_liberados': total}
