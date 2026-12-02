import sys, pickle, re, json
sys.path.insert(0, 'scripts')
from remap import norm_ext, remap_integral
from openpyxl.worksheet.formula import ArrayFormula
F = pickle.load(open('formulas.pkl', 'rb'))
names = ['Independiente0', 'Independiente', 'Bloques', 'EndUserCanales', 'EnduserInfra', 'CanalesInfra', 'Integraciom']
def canon(v):
    if isinstance(v, ArrayFormula): return ('A', v.text)
    v = norm_ext(v)
    if isinstance(v, str) and v.startswith('='):
        try: return float(v[1:])
        except: return v
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else v
def std(n):
    d = {s: dict(c) for s, c in F[n].items()}
    if n == 'Integraciom': d['Dimensionamiento'] = remap_integral(d['Dimensionamiento'])
    return d
D = {n: std(n) for n in names}
common = set.intersection(*[set(D[n]) for n in names])
total = 0; same_all = 0
per_sheet = {}
for s in sorted(common):
    keys = set().union(*[set(D[n][s]) for n in names])
    diff = 0
    for k in keys:
        vals = set(canon(D[n][s].get(k)) for n in names)
        total += 1
        if len(vals) == 1: same_all += 1
        else: diff += 1
    if diff: per_sheet[s] = diff
print(f'celdas totales (unión): {total:,}  idénticas en los 7: {same_all:,} ({same_all/total:.3%})')
print('celdas con alguna diferencia por hoja:', per_sheet)
print('\nmatriz de celdas distintas (Dimensionamiento del Integral realineado):')
print(' '*16 + ''.join(f'{n[:12]:>14}' for n in names))
for a in names:
    row = []
    for b in names:
        c = 0
        for s in common:
            ka = D[a][s]; kb = D[b][s]
            for k in set(ka) | set(kb):
                if canon(ka.get(k)) != canon(kb.get(k)): c += 1
        row.append(c)
    print(f'{a[:15]:16}' + ''.join(f'{x:>14}' for x in row))
