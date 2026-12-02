import pickle, sys, glob, openpyxl
V = pickle.load(open('/home/claude/values.pkl', 'rb'))
KEYS = {1: 'IND25', 2: 'BLQ25', 3: 'B1225', 4: 'B1325', 5: 'B2325', 6: 'T12325'}
ax = openpyxl.load_workbook(glob.glob('/home/claude/in4/Anexo_7*.xlsx')[0], data_only=True)
ANX = {s: {c.coordinate: c.value for row in ax[s].iter_rows() for c in row if c.value is not None} for s in ['02_Servicios', '03_Bloques', '04_Combinaciones', '05_Integral']}
def rel(a, b):
    if not isinstance(a, (int, float)) or not isinstance(b, (int, float)): return 0 if a == b else 1
    return abs(a - b) / max(abs(b), 1e-9) if abs(b) > 1e-9 else abs(a - b)
def check(pkl, k, factor=1.0, skip_t123=False):
    R = pickle.load(open(pkl, 'rb')); key = KEYS[k]; srv = V[key]['02_Servicios']
    mx_v = 0
    for i, r in enumerate(range(8, 43)):
        for j, c in enumerate('HIKMO'):
            exp = srv.get(f'{c}{r}'); exp = exp * factor if j == 0 and isinstance(exp, (int, float)) else exp
            mx_v = max(mx_v, rel(R['FOTO_ESCENARIOS'].get(f'{"EFGHI"[j]}{6 + i}'), exp))
    for i in range(10):
        mx_v = max(mx_v, rel(R['FOTO_ESCENARIOS'].get(f'E{45 + i}'), V[key]['PRICING'].get(f'H{16 + i}') * factor))
    mx_a = 0; n = 0
    for s, anx in ANX.items():
        for r in range(8, 80):
            if s == '05_Integral' and skip_t123: continue
            if s == '04_Combinaciones' and not anx.get(f'A{r}'): continue
            for c in 'HIJKLMNOP':
                e = anx.get(f'{c}{r}')
                if not isinstance(e, (int, float)): continue
                e2 = e * factor if c in 'HJLNP' else e
                mx_a = max(mx_a, rel(R[s].get(f'{c}{r}'), e2)); n += 1
    est = [R['ESCENARIOS'].get(f'H{r}') for r in range(12, 18)]
    tot = [round(R['RESUMEN_INTEGRADO'].get(f'{c}16') or 0) for c in 'CDEFGH']
    print(f'  escenario {k}: VIVO vs {key}: {mx_v:.1e} | Anexo integrado vs Anexo7 v1.01{" ×factor" if factor != 1 else ""} ({n} celdas): {mx_a:.1e} | estado {est} | Resumen SOL {tot}')
if __name__ == '__main__':
    tag = sys.argv[1]; factor = float(sys.argv[2]) if len(sys.argv) > 2 else 1.0
    for p in sorted(glob.glob(f'/tmp/vu/{tag}_*_r/*.pkl')):
        k = int(p.split('/')[-2].split('_')[1]); check(p, k, factor, skip_t123=(tag == 'cor'))
