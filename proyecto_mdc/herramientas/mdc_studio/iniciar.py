"""MdC Studio · editor multi-MdC para la licitación BBVA Perú.

Uso:  python iniciar.py            (usa la carpeta ./workspace)
      python iniciar.py --workspace D:\\ruta\\a\\mi_workspace --puerto 8765 --sin-navegador
      python iniciar.py --red                 (modo equipo: otros equipos de la red/VPN entran con usuario)
      python iniciar.py --usuario "Ana"       (crea o cambia la contraseña de un usuario y sale)
"""
import argparse
import json
import os
import socket
import sys
import urllib.request
import webbrowser

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


# carpeta de trabajo + proyectos\<id>\originales\_retirados\<fecha>\<nombre de MdC ≈ 100> debe quedar bajo los
# 218 caracteres que admite Excel
LARGO_MAX_WORKSPACE = 60


ALIAS_CORTO = os.path.join(os.environ.get('SystemDrive', 'C:') + os.sep, 'MdC_ws')


def alias_corto(ws):
    """Camino corto a la misma carpeta de trabajo: una unión de Windows (mklink /J) en C:\\MdC_ws que apunta a ella.
    No mueve ni copia nada; solo acorta las rutas (unos 45 caracteres), para que los MdC de nombre largo quepan en el
    límite de Windows (260) y de Excel (218). Si no se puede crear, o C:\\MdC_ws ya es otra carpeta: None."""
    if os.name != 'nt':
        return None
    import subprocess
    try:
        if os.path.exists(ALIAS_CORTO):
            return ALIAS_CORTO if os.path.samefile(ALIAS_CORTO, ws) else None
        subprocess.run(['cmd', '/c', 'mklink', '/J', ALIAS_CORTO, os.path.abspath(ws)],
                       check=True, capture_output=True)
        return ALIAS_CORTO if os.path.samefile(ALIAS_CORTO, ws) else None
    except (OSError, subprocess.CalledProcessError):
        return None


def tiene_libros(ws):
    """¿Ya hay MdC o Anexos en esa carpeta de trabajo (en ella o en algún proyecto)? Entonces no se cambia de carpeta."""
    for raiz, _dirs, files in os.walk(ws):
        if any(f.lower().endswith(('.xlsx', '.xlsm')) for f in files):
            return True
    return False


def puerto_libre(host, puerto):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind((host, puerto))
            return True
        except OSError:
            return False


def mdc_studio_en(host, puerto):
    """Carpeta de trabajo de la MdC Studio que ya responde en ese puerto (None si no es MdC Studio)."""
    try:
        with urllib.request.urlopen(f'http://{host}:{puerto}/api/estado', timeout=3) as r:
            return json.load(r).get('workspace') or '?'
    except Exception:  # noqa: BLE001
        return None


def ips_locales():
    """Direcciones de este PC en la red local / VPN (para avisar a qué URL entrar desde otros equipos)."""
    ips = set()
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(('10.255.255.255', 1))          # no envía nada: solo elige la interfaz de salida
            ips.add(s.getsockname()[0])
    except OSError:
        pass
    try:
        ips.update(socket.gethostbyname_ex(socket.gethostname())[2])
    except OSError:
        pass
    return sorted(i for i in ips if not i.startswith('127.'))


def pedir_usuario(acc, nombre=None):
    import getpass
    nombre = nombre or input('Nombre del usuario (p. ej. Ana): ').strip()
    while True:
        c1 = getpass.getpass(f'Contraseña para {nombre} (mín. 6, no se ve al escribir): ')
        if c1 == getpass.getpass('Repítala: '):
            break
        print('No coinciden; otra vez.')
    try:
        print(f'Usuario «{acc.guardar_usuario(nombre, c1)}» guardado.')
    except ValueError as e:
        print(e)


if __name__ == '__main__':
    try:
        sys.stdout.reconfigure(line_buffering=True)     # que los avisos salgan al momento
    except (AttributeError, ValueError):
        pass
    ap = argparse.ArgumentParser(description='MdC Studio')
    ap.add_argument('--workspace', default=None)
    ap.add_argument('--puerto', type=int, default=8765)
    ap.add_argument('--sin-navegador', action='store_true')
    ap.add_argument('--red', action='store_true', help='abrir a la red local / VPN con usuarios y contraseña')
    ap.add_argument('--usuario', metavar='NOMBRE', help='crear o cambiar la contraseña de un usuario y salir')
    a = ap.parse_args()
    if a.workspace is None:
        a.workspace = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'workspace')
        if os.name == 'nt' and len(a.workspace) > LARGO_MAX_WORKSPACE and not tiene_libros(a.workspace):
            corto = os.path.join(os.path.expanduser('~'), 'MdC_Studio')
            print(f'La carpeta de la app está muy adentro ({len(a.workspace)} caracteres): con los nombres largos de '
                  f'los MdC, Windows y Excel no podrían abrir los archivos. Uso como carpeta de trabajo: {corto}')
            a.workspace = corto
        elif os.name == 'nt' and len(a.workspace) > 30:
            # ya tiene libros: no se mueve, se entra por un camino corto. Umbral bajo porque cada proyecto suma
            # \proyectos\<id de 32>\ (43 caracteres) y un MdC «…_penalidades.xlsx» ya no cabía con 54
            corto = alias_corto(a.workspace)
            if corto:
                print(f'Carpeta de trabajo por el camino corto {corto} (es la misma: {a.workspace})')
                a.workspace = corto
    if os.name == 'nt' and len(os.path.abspath(a.workspace)) > LARGO_MAX_WORKSPACE:
        print(f'Ojo: la carpeta de trabajo tiene {len(os.path.abspath(a.workspace))} caracteres; con los nombres '
              'largos de los MdC puede pasar el límite de Windows (260) o de Excel (218). Conviene una más corta.')
    if a.usuario or a.red:
        from app.acceso import Acceso
        os.makedirs(a.workspace, exist_ok=True)
        acc = Acceso(a.workspace)
        if a.usuario:
            pedir_usuario(acc, a.usuario)
            sys.exit(0)
        if not acc.usuarios():
            print('Modo red: aún no hay usuarios. Cree el primero (luego puede agregar más desde la app: 👥).')
            pedir_usuario(acc)
    host = '0.0.0.0' if a.red else '127.0.0.1'
    import time
    t0 = time.time()                                    # una ventana que se está cerrando suelta el puerto en segundos
    while not puerto_libre(host, a.puerto) and mdc_studio_en('127.0.0.1', a.puerto) is None and time.time() - t0 < 10:
        time.sleep(.5)
    if not puerto_libre(host, a.puerto):
        otro = mdc_studio_en('127.0.0.1', a.puerto)
        raiz = os.path.normcase(os.path.abspath(a.workspace))
        o = os.path.normcase(os.path.abspath(otro)) if otro else ''
        mismo = bool(otro) and (o == raiz or o.startswith(os.path.join(raiz, 'proyectos') + os.sep))  # con un proyecto abierto
        if mismo:
            print(f'MdC Studio ya está abierta con este workspace en http://127.0.0.1:{a.puerto}/')
            if not a.sin_navegador:
                webbrowser.open(f'http://127.0.0.1:{a.puerto}/')
            sys.exit(0)
        libre = next((p for p in range(a.puerto + 1, a.puerto + 20) if puerto_libre(host, p)), None)
        if otro:
            print(f'Ojo: en el puerto {a.puerto} ya corre OTRA copia de MdC Studio (workspace: {otro}).')
        else:
            print(f'El puerto {a.puerto} está ocupado por otro programa.')
        if libre is None:
            sys.exit(f'No hay puertos libres entre {a.puerto + 1} y {a.puerto + 19}. Cierre la otra ventana o use --puerto.')
        print(f'Esta copia se abre en el puerto {libre}.')
        a.puerto = libre
    from app.server import run
    print(f'MdC Studio · workspace: {a.workspace}')
    print(f'Abra http://127.0.0.1:{a.puerto}/  (Ctrl+C para cerrar)')
    if a.red:
        print('MODO RED: desde otros equipos de la misma red o VPN abra:')
        for ip in ips_locales() or ['<IP de este PC>']:
            print(f'    http://{ip}:{a.puerto}/')
        print('  Entran con usuario y contraseña. Si Windows pregunta por el firewall, permita «Redes privadas».')
        print('  Este PC debe quedar encendido y con esta ventana abierta mientras el equipo trabaja.')
    run(a.workspace, host=host, port=a.puerto, open_browser=not a.sin_navegador, red=a.red)
