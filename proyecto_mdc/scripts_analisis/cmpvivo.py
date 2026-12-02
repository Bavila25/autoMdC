import openpyxl, pickle, sys
V = pickle.load(open('values.pkl','rb'))
keys = ['Independiente','Bloques','EndUserCanales','EnduserInfra','CanalesInfra','Integraciom']
f, k = sys.argv[1], int(sys.argv[2])
wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
ws = wb['FOTO_ESCENARIOS']
orig = V[keys[k-1]]['02_Servicios']
cols = ['H','I','K','M','O']
maxrel = 0; bad = []
for i, row in enumerate(ws.iter_rows(min_row=6, max_row=40, min_col=1, max_col=9, values_only=True)):
    r = 8 + i
    for j, c in enumerate(cols):
        a, b = row[4+j], orig.get(f'{c}{r}')
        if isinstance(a,(int,float)) and isinstance(b,(int,float)):
            rel = abs(a-b)/max(abs(b),1e-9) if j==0 else abs(a-b)
            maxrel = max(maxrel, rel)
            if rel > 1e-6: bad.append((row[0], c, a, b))
        elif a != b: bad.append((row[0], c, a, b))
print(f'esc{k}: max diff {maxrel:.2e}; mismatches {len(bad)}')
for x in bad[:12]: print('   ', x)
print('selector:', wb['ESCENARIOS']['C5'].value, wb['ESCENARIOS']['D5'].value, '| estado:', [wb['ESCENARIOS'][f'G{r}'].value for r in range(9,15)])
