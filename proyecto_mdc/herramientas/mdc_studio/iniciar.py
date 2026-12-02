"""MdC Studio · editor multi-MdC para la licitación BBVA Perú.

Uso:  python iniciar.py            (usa la carpeta ./workspace)
      python iniciar.py --workspace D:\\ruta\\a\\mi_workspace --puerto 8765 --sin-navegador
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='MdC Studio')
    ap.add_argument('--workspace', default=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'workspace'))
    ap.add_argument('--puerto', type=int, default=8765)
    ap.add_argument('--sin-navegador', action='store_true')
    a = ap.parse_args()
    from app.server import run
    print(f'MdC Studio · workspace: {a.workspace}')
    print(f'Abra http://127.0.0.1:{a.puerto}/  (Ctrl+C para cerrar)')
    run(a.workspace, port=a.puerto, open_browser=not a.sin_navegador)
