import os, re, shutil, subprocess, tempfile, sys, pickle, openpyxl
from concurrent.futures import ThreadPoolExecutor
NAMES = ['Independiente', 'Bloques (M01 · M02 · M03)', 'Combinación 1 · B12 End User + Canales', 'Combinación 2 · B13 End User + Infra',
         'Combinación 3 · B23 Canales + Infra', 'Integración · T123']
def variant(pkg, k, margen, out):
    d = tempfile.mkdtemp(); shutil.copytree(pkg, d + '/p')
    p = d + '/p/xl/worksheets/sheet_escenarios.xml'; x = open(p, encoding='utf-8').read()
    x = x.replace(f'<t xml:space="preserve">{NAMES[0]}</t>', f'<t xml:space="preserve">{NAMES[k - 1]}</t>', 1)
    x = re.sub(r'(<c r="D5"[^>]*><f>[^<]*</f><v>)1(</v>)', rf'\g<1>{k}\g<2>', x)
    x = re.sub(r'(<c r="C6"[^>]*><v>)[^<]*(</v>)', rf'\g<1>{margen}\g<2>', x)
    open(p, 'w', encoding='utf-8').write(x)
    subprocess.run(['python3', '-I', '/home/claude/scripts/zipit.py', d + '/p', out], check=True, capture_output=True)
    shutil.rmtree(d)
def recalc(path):
    prof = tempfile.mkdtemp(); os.makedirs(prof + '/user')
    open(prof + '/user/registrymodifications.xcu', 'w').write('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item></oor:items>')
    outd = path + '_r'; os.makedirs(outd, exist_ok=True)
    subprocess.run(['soffice', f'-env:UserInstallation=file://{prof}', '--headless', '--norestore', '--convert-to', 'xlsx', '--outdir', outd, path], check=True, capture_output=True, timeout=1800)
    shutil.rmtree(prof); return os.path.join(outd, os.path.basename(path))
def read(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    g = lambda s: {c.coordinate: c.value for row in wb[s].iter_rows() for c in row if getattr(c, 'coordinate', None) and c.value is not None}
    return {s: g(s) for s in ['FOTO_ESCENARIOS', 'RESUMEN_INTEGRADO', '02_Servicios', '03_Bloques', '04_Combinaciones', '05_Integral', 'ESCENARIOS']}
if __name__ == '__main__':
    pkg, tag, jobs = sys.argv[1], sys.argv[2], sys.argv[3:]   # jobs: k:margen
    outs = []
    for j in jobs:
        k, m = j.split(':'); out = f'/tmp/vu/{tag}_{k}_{m}.xlsx'; os.makedirs('/tmp/vu', exist_ok=True)
        variant(pkg, int(k), m, out); outs.append(out)
    with ThreadPoolExecutor(3) as ex: res = list(ex.map(recalc, outs))
    for j, r in zip(jobs, res):
        pickle.dump(read(r), open(r + '.pkl', 'wb')); print('ok', j, r)
