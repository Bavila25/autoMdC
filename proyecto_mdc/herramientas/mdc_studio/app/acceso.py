"""Acceso en red (modo equipo): usuarios con contraseña, sesión firmada y quién está conectado.

- Sin modo red la app escucha solo en 127.0.0.1 y nada de esto se exige.
- En modo red (python iniciar.py --red) se escucha en la red local / VPN. Quien abre desde el mismo PC (127.0.0.1)
  entra sin login como «anfitrión»; desde otro equipo hay que iniciar sesión.
- Usuarios en <workspace>/usuarios.json: contraseña con PBKDF2-SHA256 (nunca en claro). La cookie de sesión va
  firmada con un secreto propio del workspace; cambiar la contraseña invalida las sesiones anteriores.
- La persona actual de cada pedido queda en USUARIO (contextvar) y el registro de cambios la guarda.
"""
import base64
import contextvars
import getpass
import hashlib
import hmac
import json
import os
import re
import secrets
import threading
import time

USUARIO = contextvars.ContextVar('usuario', default=None)   # quién hace el pedido en curso
COOKIE = 'mdc_sesion'
DURACION = 14 * 24 * 3600          # la sesión dura 14 días
ITER = 200_000
NOMBRE_OK = re.compile(r'^[\w .@-]{2,40}$')
INTENTOS, VENTANA = 5, 300         # 5 intentos fallidos por IP cada 5 minutos


def anfitrion():
    try:
        return getpass.getuser() or 'anfitrión'
    except Exception:  # noqa: BLE001
        return 'anfitrión'


def es_local(ip):
    return ip in ('127.0.0.1', '::1', 'localhost') or (ip or '').startswith('127.')


class Acceso:
    def __init__(self, raiz):
        self.path = os.path.join(raiz, 'usuarios.json')
        self.lock = threading.Lock()
        self.red = False
        self.vistos = {}           # nombre -> {'ts', 'ip'}
        self.fallos = {}           # ip -> [ts]
        self.data = self._leer()

    # ------------------------------------------------------------------ persistencia
    def _leer(self):
        try:
            with open(self.path, encoding='utf-8') as fh:
                d = json.load(fh)
        except (FileNotFoundError, json.JSONDecodeError):
            d = {}
        d.setdefault('usuarios', {})
        if not d.get('secreto'):
            d['secreto'] = secrets.token_hex(32)
            self._escribir(d)
        return d

    def _escribir(self, d=None):
        d = d or self.data
        tmp = self.path + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(d, fh, ensure_ascii=False, indent=1)
        os.replace(tmp, self.path)

    # ------------------------------------------------------------------ usuarios
    @staticmethod
    def _hash(clave, sal):
        return hashlib.pbkdf2_hmac('sha256', clave.encode('utf-8'), bytes.fromhex(sal), ITER).hex()

    def usuarios(self):
        return sorted(self.data['usuarios'])

    def guardar_usuario(self, nombre, clave):
        nombre = (nombre or '').strip()
        if not NOMBRE_OK.match(nombre):
            raise ValueError('Nombre de usuario: 2 a 40 letras, números, espacios, punto, guion o @.')
        if len(clave or '') < 6:
            raise ValueError('La contraseña debe tener al menos 6 caracteres.')
        sal = secrets.token_hex(16)
        with self.lock:
            self.data['usuarios'][nombre] = {'sal': sal, 'hash': self._hash(clave, sal), 'gen': secrets.token_hex(4)}
            self._escribir()
        return nombre

    def borrar_usuario(self, nombre):
        with self.lock:
            if self.data['usuarios'].pop(nombre, None) is None:
                raise ValueError(f'No existe el usuario {nombre}.')
            self._escribir()
            self.vistos.pop(nombre, None)

    def verificar(self, nombre, clave, ip=''):
        ahora = time.time()
        f = [t for t in self.fallos.get(ip, []) if ahora - t < VENTANA]
        self.fallos[ip] = f
        if len(f) >= INTENTOS:
            raise PermissionError('Demasiados intentos fallidos. Espere 5 minutos.')
        u = self.data['usuarios'].get((nombre or '').strip())
        if u and hmac.compare_digest(u['hash'], self._hash(clave or '', u['sal'])):
            self.fallos.pop(ip, None)
            return True
        f.append(ahora)
        return False

    # ------------------------------------------------------------------ sesión (cookie firmada)
    def _firma(self, texto):
        return hmac.new(bytes.fromhex(self.data['secreto']), texto.encode('utf-8'), hashlib.sha256).hexdigest()

    def emitir(self, nombre):
        u = self.data['usuarios'][nombre]
        cuerpo = f'{nombre}|{int(time.time()) + DURACION}|{u.get("gen", "")}'
        return base64.urlsafe_b64encode(f'{cuerpo}|{self._firma(cuerpo)}'.encode('utf-8')).decode('ascii')

    def leer_sesion(self, token):
        try:
            nombre, exp, gen, firma = base64.urlsafe_b64decode(token.encode('ascii')).decode('utf-8').rsplit('|', 3)
        except Exception:  # noqa: BLE001
            return None
        if not hmac.compare_digest(firma, self._firma(f'{nombre}|{exp}|{gen}')) or int(exp) < time.time():
            return None
        u = self.data['usuarios'].get(nombre)
        if not u or u.get('gen', '') != gen:          # borrado o cambió la contraseña
            return None
        return nombre

    # ------------------------------------------------------------------ quién está conectado
    def visto(self, nombre, ip):
        self.vistos[nombre] = {'ts': time.time(), 'ip': ip}

    def conectados(self, segundos=40):
        ahora = time.time()
        return sorted(n for n, v in self.vistos.items() if ahora - v['ts'] < segundos)
